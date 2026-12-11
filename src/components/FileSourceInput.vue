<script setup lang="ts">
import { computed, onMounted, ref, watch } from 'vue'
import CommandPanel from './CommandPanel.vue'
import { generateListCommands } from '../lib/ui/shell'
import { useShell } from '../composables/useShell'
import { useFileSource } from '../composables/useFileSource'
import { t } from '../i18n'

const {
  desktop,
  entries,
  folderPath,
  pastedText,
  hasEntries,
  sizeLabel,
  error,
  busy,
  sizeOf,
  chooseFolder,
  applyFolderPath,
  reload,
  loadPasted,
  loadTxtFile,
  clear,
} = useFileSource()

const txtInput = ref<HTMLInputElement | null>(null)
const pathInput = ref(folderPath.value)

watch(folderPath, (value) => {
  if (value !== '') pathInput.value = value
})

function applyPath(): void {
  if (busy.value) return
  void applyFolderPath(pathInput.value)
}

const { active: shell } = useShell()
const listCommands = computed(() => generateListCommands(shell.value, { clipboard: true }))
/** 粘贴框的示例：跟着语言走，别在英文界面里摆一段中文样例。 */
const pastedSample = computed(() =>
  [t('张三的作业.docx'), t('李四 作业.pdf'), t('王五.docx')].join('\n'),
)
const listHint = computed(() =>
  shell.value === 'linux-bash'
    ? t('执行后文件名会打印并复制到剪贴板（需要安装 xclip 或 wl-copy）；回到本页在输入框按 Ctrl / Cmd + V 粘贴。')
    : t('执行后文件名会打印在终端，同时写入剪贴板；回到本页在输入框按 Ctrl / Cmd + V 直接粘贴。'),
)

onMounted(() => {
  // 桌面端恢复上次的文件夹后自动重新列一次，保证文件清单是最新的。
  if (desktop && folderPath.value !== '' && entries.value.length === 0) void reload()
})

function parsePasted(): void {
  loadPasted(pastedText.value)
}

async function onTxtChange(event: Event): Promise<void> {
  const input = event.target as HTMLInputElement
  const file = input.files?.[0]
  if (file) await loadTxtFile(file)
  input.value = ''
}
</script>

<template>
  <div class="source">
    <!-- 桌面端：选择文件夹 -->
    <section v-if="desktop" class="pane desktop">
      <div class="pane-head">
        <h3>{{ t('选择作业文件夹') }}</h3>
        <span class="chip">{{ t('桌面端') }}</span>
      </div>
      <p class="muted">{{ t('应用会读取该文件夹下的文件（不递归、跳过子目录与隐藏文件）。') }}</p>
      <div class="row">
        <button type="button" class="btn btn-primary" :disabled="busy" @click="chooseFolder">
          {{ busy ? t('读取中…') : t('选择作业文件夹') }}
        </button>
        <button type="button" class="btn" :disabled="busy || !folderPath" @click="reload">
          {{ t('刷新列表') }}
        </button>
        <button type="button" class="btn btn-ghost" :disabled="!hasEntries" @click="clear">
          {{ t('清空') }}
        </button>
      </div>

      <div class="path-row">
        <input
          v-model="pathInput"
          class="field"
          type="text"
          :placeholder="t('或直接输入文件夹路径，例如 D:\\作业')"
          :aria-label="t('文件夹路径')"
          @keydown.enter.prevent="applyPath"
        />
        <button
          type="button"
          class="btn"
          :disabled="busy || pathInput.trim() === ''"
          :title="t('校验路径并读取其中的文件')"
          @click="applyPath"
        >
          {{ t('使用此路径') }}
        </button>
      </div>
      <p class="faint tiny">
        {{ t('系统选择框只返回文件夹路径，无法读取框内已打开的文件；选完或输入后，下方会列出该文件夹里的文件。') }}
      </p>
      <p v-if="folderPath" class="folder" :title="folderPath">{{ folderPath }}</p>
    </section>

    <!-- 网页端：先给取文件名的命令，再给粘贴输入框 -->
    <CommandPanel
      v-if="!desktop"
      :commands="listCommands"
      :title="t('获取文件名列表（自动复制）')"
      :hint="listHint"
    />

    <section v-if="!desktop" class="pane web">
      <div class="pane-head">
        <h3>{{ t('粘贴文件名列表') }}</h3>
        <span class="chip">{{ t('网页端') }}</span>
      </div>
      <p class="muted">
        {{ t('把作业文件夹里的文件名粘贴到这里，每行一个。浏览器不允许网页读取本地目录，这是硬限制，所以网页端以「生成命令」而不是「直接重命名」的方式工作。') }}
      </p>
      <textarea
        v-model="pastedText"
        class="field"
        rows="6"
        spellcheck="false"
        :placeholder="pastedSample"
      />
      <div class="row">
        <button type="button" class="btn btn-primary" @click="parsePasted" :disabled="!pastedText.trim()">{{ t('解析列表') }}</button>
        <input ref="txtInput" type="file" accept=".txt,text/plain" class="hidden-input" @change="onTxtChange" />
        <button type="button" class="btn" @click="txtInput?.click()">{{ t('上传 .txt 文件') }}</button>
        <button type="button" class="btn btn-ghost" :disabled="!hasEntries" @click="clear">{{ t('清空') }}</button>
      </div>
    </section>

    <p v-if="error" class="alert" role="alert">{{ error }}</p>

    <section v-if="hasEntries" class="file-panel">
      <header class="file-head">
        <h3>{{ t('文件清单') }}</h3>
        <span class="faint tiny">
          {{ t('{count} 个文件', { count: entries.length }) }}<template v-if="sizeLabel"> · {{ sizeLabel }}</template>
        </span>
      </header>
      <ul class="file-list">
        <li v-for="(name, index) in entries" :key="name" class="file-item">
          <span class="file-index">{{ index + 1 }}</span>
          <span class="file-name" :title="name">{{ name }}</span>
          <span v-if="sizeOf(name)" class="file-size faint">{{ sizeOf(name) }}</span>
        </li>
      </ul>
    </section>
  </div>
</template>

<style scoped>
.source {
  display: flex;
  flex-direction: column;
  gap: var(--space-3);
}

.pane {
  display: flex;
  flex-direction: column;
  gap: var(--space-2);
  padding: var(--space-4);
  border: 1px solid var(--border);
  border-radius: var(--radius-md);
  background: var(--surface-muted);
}

.pane-head {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: var(--space-2);
}

.pane-head h3 {
  font-size: 14px;
}

.pane p {
  font-size: 13px;
}

.row {
  display: flex;
  flex-wrap: wrap;
  gap: var(--space-2);
  align-items: center;
}

.path-row {
  display: flex;
  align-items: center;
  gap: var(--space-2);
}

.path-row .field {
  flex: 1;
  min-width: 0;
}

.path-row .btn {
  flex: none;
}

.folder {
  font-family: var(--font-mono);
  font-size: 12px;
  color: var(--text-muted);
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
  padding: 6px 10px;
  border-radius: var(--radius-sm);
  background: var(--surface);
  border: 1px solid var(--border);
}

.hidden-input {
  display: none;
}

.alert {
  padding: 8px 12px;
  border-radius: var(--radius-sm);
  border: 1px solid color-mix(in srgb, var(--danger) 30%, transparent);
  background: var(--danger-soft);
  color: var(--danger);
  font-size: 13px;
}

.file-panel {
  display: flex;
  flex-direction: column;
  gap: var(--space-2);
}

.file-head {
  display: flex;
  align-items: baseline;
  justify-content: space-between;
  gap: var(--space-2);
}

.file-head h3 {
  font-size: 14px;
}

.tiny {
  font-size: 11.5px;
}

.file-list {
  list-style: none;
  margin: 0;
  padding: 4px;
  max-height: 300px;
  overflow: auto;
  border: 1px solid var(--border);
  border-radius: var(--radius-md);
  background: var(--surface);
}

.file-item {
  display: flex;
  align-items: center;
  gap: var(--space-2);
  padding: 6px 8px;
  border-radius: var(--radius-sm);
  font-size: 13px;
}

.file-item:nth-child(odd) {
  background: var(--surface-hover);
}

.file-index {
  width: 26px;
  flex: none;
  color: var(--text-faint);
  font-size: 11.5px;
  font-variant-numeric: tabular-nums;
}

.file-name {
  flex: 1;
  min-width: 0;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.file-size {
  flex: none;
  font-size: 11.5px;
  font-variant-numeric: tabular-nums;
}
</style>
