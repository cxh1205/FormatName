<script setup lang="ts">
import { ref } from 'vue'
import { copyText } from '../lib/clipboard'
import { useShell } from '../composables/useShell'
import ShellTabs from './ShellTabs.vue'
import TerminalGuide from './TerminalGuide.vue'

const props = defineProps<{
  commands: string
  title?: string
  hint?: string
}>()

const { systemOS } = useShell()
const showGuide = ref(false)
const copied = ref(false)
const copyError = ref<string | null>(null)

async function copy(): Promise<void> {
  try {
    await copyText(props.commands)
    copied.value = true
    copyError.value = null
    window.setTimeout(() => {
      copied.value = false
    }, 2000)
  } catch (error) {
    copyError.value = `复制失败：${error instanceof Error ? error.message : String(error)}`
  }
}
</script>

<template>
  <section class="command-panel">
    <header class="panel-head">
      <div class="head-left">
        <h3>{{ title ?? '命令' }}</h3>
        <ShellTabs />
      </div>
      <button
        type="button"
        class="info-btn"
        title="如何在这个文件夹里打开终端"
        aria-label="如何在这个文件夹里打开终端"
        :aria-expanded="showGuide"
        @click="showGuide = true"
      >
        ⓘ
      </button>
    </header>

    <p v-if="hint" class="hint faint">{{ hint }}</p>

    <pre class="commands" data-testid="commands">{{ commands || '（还没有可生成的命令）' }}</pre>

    <div class="row">
      <button type="button" class="btn btn-primary" :disabled="props.commands === ''" @click="copy">
        {{ copied ? '已复制' : '复制全部' }}
      </button>
      <span v-if="copyError" class="alert" role="alert">{{ copyError }}</span>
    </div>

    <TerminalGuide v-if="showGuide" :os="systemOS" @close="showGuide = false" />
  </section>
</template>

<style scoped>
.command-panel {
  display: flex;
  flex-direction: column;
  gap: var(--space-2);
}

.panel-head {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: var(--space-2);
}

.head-left {
  display: flex;
  align-items: center;
  gap: var(--space-3);
  flex-wrap: wrap;
  min-width: 0;
}

.panel-head h3 {
  font-size: 13.5px;
}

.info-btn {
  display: grid;
  place-items: center;
  width: 24px;
  height: 24px;
  border: 1px solid var(--border);
  border-radius: 50%;
  background: var(--surface);
  color: var(--text-muted);
  font-size: 12px;
  cursor: pointer;
  transition: color 120ms ease, border-color 120ms ease;
}

.info-btn:hover {
  color: var(--accent);
  border-color: var(--accent);
}

.hint {
  font-size: 12px;
  line-height: 1.55;
}

.commands {
  margin: 0;
  padding: var(--space-3) var(--space-4);
  border: 1px solid var(--border);
  border-radius: var(--radius-md);
  background: var(--surface-muted);
  font-family: var(--font-mono);
  font-size: 12.5px;
  line-height: 1.7;
  max-height: 260px;
  overflow: auto;
  white-space: pre;
}

.row {
  display: flex;
  align-items: center;
  gap: var(--space-2);
  flex-wrap: wrap;
}

.alert {
  padding: 6px 10px;
  border-radius: var(--radius-sm);
  border: 1px solid color-mix(in srgb, var(--danger) 30%, transparent);
  background: var(--danger-soft);
  color: var(--danger);
  font-size: 12.5px;
}
</style>
