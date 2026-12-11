<script setup lang="ts">
import { ref } from 'vue'
import { copyText } from '../engine/shared/clipboard'
import { EngineError } from '../engine/contract'
import { useShell } from '../composables/useShell'
import ShellTabs from './ShellTabs.vue'
import TerminalGuide from './TerminalGuide.vue'
import { t } from '../i18n'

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
    copyError.value = t('复制失败：{message}', {
      message: error instanceof EngineError ? t('浏览器拒绝了复制请求') : String(error),
    })
  }
}
</script>

<template>
  <section class="command-panel">
    <header class="panel-head">
      <div class="head-left">
        <h3>{{ title ?? t('命令') }}</h3>
        <ShellTabs />
      </div>
      <button
        type="button"
        class="btn btn-sm guide-btn"
        :title="t('如何在这个文件夹里打开终端')"
        :aria-expanded="showGuide"
        @click="showGuide = true"
      >
        <span aria-hidden="true">ⓘ</span>
        {{ t('如何打开终端') }}
      </button>
    </header>

    <p v-if="hint" class="hint faint">{{ hint }}</p>

    <pre class="commands" data-testid="commands">{{ commands || t('（还没有可生成的命令）') }}</pre>

    <div class="row">
      <button type="button" class="btn btn-primary" :disabled="props.commands === ''" @click="copy">
        {{ copied ? t('已复制') : t('复制命令') }}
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

.guide-btn {
  gap: 6px;
  font-size: 12.5px;
  color: var(--text);
  border-color: var(--border-strong);
  background: var(--surface);
}

.guide-btn:hover {
  color: var(--accent);
  border-color: var(--accent);
  background: var(--accent-softer);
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
