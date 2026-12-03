<script setup lang="ts">
import { computed, ref } from 'vue'
import { onClickOutside } from '@vueuse/core'
import StepIndicator from './components/StepIndicator.vue'
import StepTransition from './components/StepTransition.vue'
import ThemeSettings from './components/ThemeSettings.vue'
import PluginMarket from './components/PluginMarket.vue'
import Step1Roster from './components/steps/Step1Roster.vue'
import Step2Keywords from './components/steps/Step2Keywords.vue'
import Step3Format from './components/steps/Step3Format.vue'
import Step4Files from './components/steps/Step4Files.vue'
import Step5Mapping from './components/steps/Step5Mapping.vue'
import Step6Execute from './components/steps/Step6Execute.vue'
import { useWorkflow } from './composables/useWorkflow'
import { useTheme } from './composables/useTheme'
import { closeWindow, minimizeWindow, toggleMaximizeWindow, windowChrome } from './lib/backend'
import type { StepIndex } from './lib/types'

const {
  step,
  direction,
  blockReason,
  canGoNext,
  canGoPrev,
  furthestReachable,
  goTo,
  next,
  prev,
  hydrated,
  saving,
  lastSavedAt,
} = useWorkflow()
const { resolvedMode, toggleMode } = useTheme()

const saveLabel = computed(() => {
  if (!hydrated.value) return '正在恢复上次进度…'
  if (saving.value) return '保存中…'
  return lastSavedAt.value ? '已自动保存' : '尚未保存'
})

const stepComponents = {
  1: Step1Roster,
  2: Step2Keywords,
  3: Step3Format,
  4: Step4Files,
  5: Step5Mapping,
  6: Step6Execute,
} as const satisfies Record<StepIndex, unknown>

const currentComponent = computed(() => stepComponents[step.value])

const showSettings = ref(false)
const showPlugins = ref(false)
const headerActions = ref<HTMLElement | null>(null)
onClickOutside(headerActions, () => {
  showSettings.value = false
})

/** 桌面端沉浸式标题栏：Windows/Linux 自绘按钮，macOS 保留原生红绿灯。 */
const chrome = windowChrome()
const showCustomControls = chrome === 'custom'
const isMacNative = chrome === 'native'
</script>

<template>
  <div class="app-shell" :class="{ 'mac-native': isMacNative }">
    <div class="app">
      <!-- 顶部品牌、设置与步骤导航在滚动时吸顶；桌面端同时作为可拖拽的标题栏 -->
      <div class="app-top">
        <header class="app-header" data-tauri-drag-region>
          <div class="brand" data-tauri-drag-region>
            <span class="brand-mark" aria-hidden="true">F</span>
            <span class="brand-text">
              <strong>FormatName</strong>
              <span class="brand-version">3.0</span>
            </span>
          </div>

          <div class="header-right">
            <div ref="headerActions" class="header-actions">
              <button
                type="button"
                class="btn btn-ghost btn-sm icon-btn"
                :aria-label="resolvedMode === 'dark' ? '切换到亮色模式' : '切换到暗色模式'"
                :title="resolvedMode === 'dark' ? '切换到亮色模式' : '切换到暗色模式'"
                @click="toggleMode()"
              >
                <span aria-hidden="true">{{ resolvedMode === 'dark' ? '☀' : '☾' }}</span>
              </button>
              <button
                type="button"
                class="btn btn-ghost btn-sm"
                aria-haspopup="dialog"
                :aria-expanded="showPlugins"
                @click="showPlugins = true"
              >
                插件
              </button>
              <button
                type="button"
                class="btn btn-ghost btn-sm"
                aria-haspopup="dialog"
                :aria-expanded="showSettings"
                @click="showSettings = !showSettings"
              >
                外观
              </button>
              <ThemeSettings v-if="showSettings" @close="showSettings = false" />
            </div>

            <div v-if="showCustomControls" class="window-controls">
              <button
                type="button"
                class="window-btn"
                aria-label="最小化"
                title="最小化"
                @click="minimizeWindow()"
              >
                <span aria-hidden="true">─</span>
              </button>
              <button
                type="button"
                class="window-btn"
                aria-label="最大化 / 还原"
                title="最大化 / 还原"
                @click="toggleMaximizeWindow()"
              >
                <span aria-hidden="true">▢</span>
              </button>
              <button
                type="button"
                class="window-btn close"
                aria-label="关闭"
                title="关闭"
                @click="closeWindow()"
              >
                <span aria-hidden="true">✕</span>
              </button>
            </div>
          </div>
        </header>

        <div class="app-indicator">
          <StepIndicator :current="step" :reachable="furthestReachable" @select="goTo" />
        </div>
      </div>

    <PluginMarket v-if="showPlugins" @close="showPlugins = false" />

    <main class="app-main">
      <StepTransition :step-key="step" :direction="direction">
        <component :is="currentComponent" />
      </StepTransition>
    </main>
    </div>

    <footer class="app-footer">
      <p class="footer-hint">
        <template v-if="step === 6">
          <span class="faint">执行后仍可回到任意步骤修改，改动会自动重置后续结果。</span>
        </template>
        <template v-else-if="blockReason">
          <span class="chip chip-warning">{{ blockReason }}</span>
        </template>
        <template v-else>
          <span class="faint">本步已就绪，可以继续。</span>
        </template>
      </p>

      <div class="footer-actions">
        <span class="save-state faint" :title="'工作流状态会在步骤切换与关键改动后自动保存'">{{ saveLabel }}</span>
        <button type="button" class="btn" :disabled="!canGoPrev" @click="prev">上一步</button>
        <button
          v-if="step < 6"
          type="button"
          class="btn btn-primary"
          :disabled="!canGoNext"
          @click="next"
        >
          下一步
        </button>
      </div>
    </footer>
  </div>
</template>

<style scoped>
.app-shell {
  display: flex;
  flex-direction: column;
  min-height: 100vh;
}

.app {
  --app-gutter: var(--space-5);
  flex: 1;
  display: flex;
  flex-direction: column;
  gap: var(--space-4);
  width: min(920px, 100%);
  margin: 0 auto;
  padding: 0 var(--app-gutter) var(--space-4);
}

/* 顶部导航整体吸顶：品牌、设置、步骤圆点滚动时始终可见 */
.app-top {
  position: sticky;
  top: 0;
  z-index: 20;
  display: flex;
  flex-direction: column;
  gap: var(--space-2);
  margin: 0 calc(var(--app-gutter) * -1);
  padding: var(--space-3) var(--app-gutter) var(--space-2);
  /* 用与 body 完全相同的固定渐变做底：不透出内容，也和页面背景严丝合缝。
     Windows WebView2 对 backdrop-filter 支持不稳定，因此不依赖模糊。 */
  background-color: var(--bg);
  background-image: var(--bg-gradient);
  background-attachment: fixed;
  border-bottom: 1px solid color-mix(in srgb, var(--border) 55%, transparent);
}

.app-header {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: var(--space-3);
}

.brand {
  display: flex;
  align-items: center;
  gap: 10px;
}

.brand-mark {
  display: grid;
  place-items: center;
  width: 30px;
  height: 30px;
  border-radius: 9px;
  background: var(--accent);
  color: var(--accent-contrast);
  font-weight: 750;
  font-size: 15px;
  box-shadow: 0 6px 16px -8px var(--accent);
}

.brand-text {
  display: flex;
  align-items: baseline;
  gap: 7px;
  font-size: 15px;
}

.brand-text strong {
  font-weight: 680;
  letter-spacing: -0.01em;
}

.brand-version {
  font-size: 11px;
  font-weight: 600;
  color: var(--accent);
  background: var(--accent-soft);
  padding: 1px 6px;
  border-radius: 999px;
}

.header-actions {
  position: relative;
  display: flex;
  align-items: center;
  gap: 4px;
}

.header-right {
  display: flex;
  align-items: center;
  gap: var(--space-2);
}

/* ---------- 沉浸式标题栏（Windows / Linux 自绘） ---------- */

.window-controls {
  display: flex;
  align-items: center;
  gap: 2px;
  margin-left: var(--space-1);
  padding-left: var(--space-2);
  border-left: 1px solid var(--border);
}

.window-btn {
  display: grid;
  place-items: center;
  width: 30px;
  height: 26px;
  border: 1px solid transparent;
  border-radius: 6px;
  background: transparent;
  color: var(--text-muted);
  font-size: 11px;
  line-height: 1;
  cursor: pointer;
  transition: background-color 120ms ease, color 120ms ease, border-color 120ms ease;
}

.window-btn:hover {
  background: var(--surface-muted);
  border-color: var(--border);
  color: var(--text);
}

.window-btn.close:hover {
  background: var(--danger);
  border-color: transparent;
  color: #fff;
}

/* macOS 用原生红绿灯叠加在内容上，给左侧留出避让空间 */
.mac-native .app-header {
  padding-left: 64px;
}

.icon-btn {
  /* 与其它 .btn-sm 同高：padding 保持上下 6px，只把宽度收窄成方形 */
  width: 34px;
  padding: 6px 0;
  font-size: 15px;
  line-height: inherit;
}

.app-indicator {
  padding: 0 var(--space-2);
}

.app-main {
  flex: 1;
  min-height: 0;
}

.app-footer {
  position: sticky;
  bottom: 0;
  /* 高于表格吸顶表头（z-index: 2）与顶部导航（20），避免被内容盖住 */
  z-index: 30;
  /* 比中间工作区（920px）略宽，但不撑满整页 */
  width: min(920px, calc(100vw - 24px));
  margin: 0 auto var(--space-3);
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: var(--space-3);
  flex-wrap: wrap;
  padding: var(--space-3) var(--space-4);
  border: 1px solid var(--border);
  border-radius: var(--radius-lg);
  background: color-mix(in srgb, var(--surface) 88%, transparent);
  backdrop-filter: blur(12px);
  box-shadow: var(--shadow-card);
}

.footer-hint {
  font-size: 13px;
  min-height: 20px;
}

.footer-actions {
  display: flex;
  align-items: center;
  gap: var(--space-2);
}

.save-state {
  font-size: 12px;
  margin-right: var(--space-1);
  white-space: nowrap;
}

@media (max-width: 560px) {
  .app {
    --app-gutter: var(--space-3);
  }

  .app-footer {
    padding: var(--space-3);
  }

  .footer-hint {
    order: 2;
    width: 100%;
  }
}
</style>
