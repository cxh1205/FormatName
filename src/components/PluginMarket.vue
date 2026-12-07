<script setup lang="ts">
import { onMounted, ref } from 'vue'
import {
  getInstances,
  install,
  registerBuiltins,
  uninstall,
} from '../lib/pluginHost'
import type { PluginInstance } from '../lib/types'

const emit = defineEmits<{ close: [] }>()

const instances = ref<PluginInstance[]>([])
const busyId = ref<string | null>(null)
const notice = ref<string | null>(null)

function refresh(): void {
  instances.value = getInstances()
}

onMounted(() => {
  registerBuiltins()
  refresh()
})

async function toggleInstall(instance: PluginInstance): Promise<void> {
  const { manifest } = instance
  if (manifest.status !== 'available') {
    notice.value = '内容识别将在后续版本提供，3.0 仅基于文件名匹配。'
    return
  }
  busyId.value = manifest.id
  notice.value = null
  try {
    if (instance.status === 'installed') {
      uninstall(manifest.id)
    } else {
      await install(manifest.id)
    }
  } catch (error) {
    notice.value = error instanceof Error ? error.message : String(error)
  } finally {
    busyId.value = null
    refresh()
  }
}

function capabilityLabel(capability: string): string {
  if (capability === 'extract-text') return '文本提取'
  if (capability === 'extract-semantic') return '语义提取'
  return 'OCR'
}

function statusLabel(instance: PluginInstance): string {
  if (instance.status === 'installed') return '已安装'
  if (instance.status === 'installing') return '安装中'
  if (instance.status === 'error') return '出错'
  return '未安装'
}
</script>

<template>
  <div class="overlay" role="dialog" aria-modal="true" aria-label="插件市场" @click.self="emit('close')">
    <div class="market card">
      <header class="market-head">
        <div>
          <h2>插件市场</h2>
          <p class="muted tiny">3.0 仅基于文件名匹配。插件用于内容识别，将在后续版本提供。</p>
        </div>
        <button type="button" class="btn btn-ghost btn-sm" aria-label="关闭插件市场" @click="emit('close')">
          ✕
        </button>
      </header>

      <p v-if="notice" class="notice" role="alert">{{ notice }}</p>

      <ul class="plugin-list">
        <li v-for="instance in instances" :key="instance.manifest.id" class="plugin" :class="{ future: instance.manifest.status !== 'available' }">
          <div class="plugin-main">
            <div class="plugin-title">
              <h3>{{ instance.manifest.name }}</h3>
              <span class="faint tiny">v{{ instance.manifest.version }}</span>
              <span v-if="instance.manifest.status !== 'available'" class="chip chip-warning">即将推出</span>
              <span v-else class="chip" :class="instance.status === 'installed' ? 'chip-success' : 'chip-accent'">
                {{ statusLabel(instance) }}
              </span>
            </div>
            <p class="muted tiny">{{ instance.manifest.description }}</p>
            <div class="plugin-meta">
              <span v-for="extension in instance.manifest.supportedExtensions" :key="extension" class="chip">
                {{ extension }}
              </span>
              <span v-for="capability in instance.manifest.capabilities" :key="capability" class="chip">
                {{ capabilityLabel(capability) }}
              </span>
              <span v-if="instance.manifest.runtimeDependency === 'pandoc'" class="chip chip-warning">
                需要 pandoc
              </span>
            </div>
          </div>

          <div class="plugin-actions">
            <button
              v-if="instance.manifest.status === 'available'"
              type="button"
              class="btn btn-sm"
              :class="instance.status === 'installed' ? '' : 'btn-primary'"
              :disabled="busyId === instance.manifest.id"
              @click="toggleInstall(instance)"
            >
              {{ busyId === instance.manifest.id ? '处理中…' : instance.status === 'installed' ? '卸载' : '安装' }}
            </button>
            <button
              v-else
              type="button"
              class="btn btn-sm"
              disabled
              title="内容识别将在后续版本提供，3.0 仅基于文件名匹配。"
              @click="toggleInstall(instance)"
            >
              安装
            </button>
          </div>
        </li>
      </ul>

      <footer class="market-foot faint tiny">
        插件是「外部二进制 + manifest」，与 Tauri 的 Rust 插件不是一回事；3.0 不分发插件二进制。
      </footer>
    </div>
  </div>
</template>

<style scoped>
.overlay {
  position: fixed;
  inset: 0;
  z-index: 60;
  display: grid;
  place-items: center;
  padding: var(--space-4);
  background: color-mix(in srgb, #000 45%, transparent);
  backdrop-filter: blur(2px);
  animation: overlay-in 160ms ease;
}

@keyframes overlay-in {
  from {
    opacity: 0;
  }
}

.market {
  width: min(680px, 100%);
  max-height: min(80vh, 720px);
  display: flex;
  flex-direction: column;
  gap: var(--space-3);
  padding: var(--space-5);
  box-shadow: var(--shadow-pop);
  animation: market-in 180ms var(--step-easing);
}

@keyframes market-in {
  from {
    opacity: 0;
    transform: translateY(8px);
  }
}

.market-head {
  display: flex;
  align-items: flex-start;
  justify-content: space-between;
  gap: var(--space-3);
}

.market-head h2 {
  font-size: 17px;
}

.tiny {
  font-size: 12px;
}

.notice {
  padding: 8px 12px;
  border-radius: var(--radius-sm);
  border: 1px solid color-mix(in srgb, var(--warning) 30%, transparent);
  background: var(--warning-soft);
  color: var(--warning);
  font-size: 13px;
}

.plugin-list {
  list-style: none;
  margin: 0;
  padding: 0;
  display: flex;
  flex-direction: column;
  gap: var(--space-2);
  overflow: auto;
}

.plugin {
  display: flex;
  align-items: flex-start;
  justify-content: space-between;
  gap: var(--space-3);
  padding: var(--space-3) var(--space-4);
  border: 1px solid var(--border);
  border-radius: var(--radius-md);
  background: var(--surface-muted);
}

.plugin.future {
  opacity: 0.82;
}

.plugin-main {
  display: flex;
  flex-direction: column;
  gap: 5px;
  min-width: 0;
}

.plugin-title {
  display: flex;
  align-items: center;
  flex-wrap: wrap;
  gap: 7px;
}

.plugin-title h3 {
  font-size: 14px;
}

.plugin-meta {
  display: flex;
  flex-wrap: wrap;
  gap: 4px;
}

.plugin-actions {
  display: flex;
  flex: none;
  align-items: center;
}

.market-foot {
  padding-top: var(--space-2);
  border-top: 1px dashed var(--border);
}
</style>
