<script setup lang="ts">
import { computed, onBeforeUnmount, onMounted } from 'vue'
import { registerOverlay } from '../composables/useBackOverlay'
import type { OSKind } from '../engine/shared/platform'
import { terminalGuide } from '../lib/ui/shell'
import { t } from '../i18n'

const props = defineProps<{ os: OSKind }>()
const emit = defineEmits<{ close: [] }>()

const guide = computed(() => terminalGuide(props.os))

// 安卓返回键先收起这个弹窗，而不是直接退出页面。
// 弹窗关闭后组件卸载，注销函数把压入的历史条目还回去。
let releaseOverlay: (() => void) | null = null
onMounted(() => {
  releaseOverlay = registerOverlay(() => emit('close'))
})
onBeforeUnmount(() => {
  releaseOverlay?.()
  releaseOverlay = null
})
</script>

<template>
  <div class="overlay" role="dialog" aria-modal="true" :aria-label="t('如何打开终端')" @click.self="emit('close')">
    <div class="guide card">
      <header class="guide-head">
        <h3>{{ t('如何打开终端') }}</h3>
        <button type="button" class="btn btn-ghost btn-sm" :aria-label="t('关闭')" @click="emit('close')">✕</button>
      </header>

      <ol class="steps">
        <li v-for="(step, index) in guide.steps" :key="index">{{ t(step) }}</li>
      </ol>

      <p v-if="guide.note" class="note faint">{{ t(guide.note) }}</p>

      <footer class="guide-foot">
        <button type="button" class="btn btn-primary" @click="emit('close')">{{ t('知道了') }}</button>
      </footer>
    </div>
  </div>
</template>

<style scoped>
.overlay {
  position: fixed;
  inset: 0;
  z-index: 80;
  display: grid;
  place-items: center;
  padding: var(--space-4);
  background: color-mix(in srgb, #000 45%, transparent);
  backdrop-filter: blur(2px);
  animation: fade-in 140ms ease;
}

@keyframes fade-in {
  from {
    opacity: 0;
  }
}

.guide {
  width: min(460px, 100%);
  display: flex;
  flex-direction: column;
  gap: var(--space-3);
  padding: var(--space-5);
  box-shadow: var(--shadow-pop);
}

.guide-head {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: var(--space-2);
}

.guide-head h3 {
  font-size: 15px;
}

.steps {
  margin: 0;
  padding-left: 20px;
  display: flex;
  flex-direction: column;
  gap: 8px;
  font-size: 13px;
  line-height: 1.6;
}

.note {
  font-size: 12px;
  padding: 8px 10px;
  border-radius: var(--radius-sm);
  background: var(--surface-muted);
}

.guide-foot {
  display: flex;
  justify-content: flex-end;
}
</style>
