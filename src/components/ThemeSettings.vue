<script setup lang="ts">
import { onBeforeUnmount, onMounted } from 'vue'
import { registerOverlay } from '../composables/useBackOverlay'
import { useTheme, type ThemeMode } from '../composables/useTheme'
import { engine } from '../engine'
import { useI18n } from '../i18n'
import CliGuide from './CliGuide.vue'

const emit = defineEmits<{ close: [] }>()

const { mode, resolvedMode, accent, presets, setMode, setAccent, resetAccent } = useTheme()
const { locale, locales, t, setLocale } = useI18n()

/** fmn 引导只在桌面端出现（能力位由引擎给出）。 */
const showCliGuide = engine.capabilities.cliGuide

// 安卓返回键先收起设置面板，而不是直接退出页面。
// 面板关闭（按钮、点外面、返回键）后本组件会卸载，注销函数顺手把压入的历史条目还回去。
let releaseOverlay: (() => void) | null = null
onMounted(() => {
  releaseOverlay = registerOverlay(() => emit('close'))
})
onBeforeUnmount(() => {
  releaseOverlay?.()
  releaseOverlay = null
})

const modeOptions: { value: ThemeMode; label: string; icon: string }[] = [
  { value: 'auto', label: '跟随系统', icon: '🖥' },
  { value: 'light', label: '亮色', icon: '☀' },
  { value: 'dark', label: '暗色', icon: '☾' },
]
</script>

<template>
  <div class="settings card" role="dialog" :aria-label="t('设置')">
    <header class="settings-head">
      <h3>{{ t('设置') }}</h3>
      <button type="button" class="btn btn-ghost btn-sm" :aria-label="t('关闭设置')" @click="emit('close')">
        ✕
      </button>
    </header>

    <div class="settings-group">
      <p class="settings-label">{{ t('语言') }}</p>
      <div class="segmented">
        <button
          v-for="option in locales"
          :key="option.value"
          type="button"
          class="segmented-item"
          :class="{ active: locale === option.value }"
          @click="setLocale(option.value)"
        >
          {{ option.label }}
        </button>
      </div>
    </div>

    <div class="settings-group">
      <p class="settings-label">{{ t('主题') }}</p>
      <div class="segmented">
        <button
          v-for="option in modeOptions"
          :key="option.value"
          type="button"
          class="segmented-item"
          :class="{ active: mode === option.value }"
          @click="setMode(option.value)"
        >
          <span aria-hidden="true">{{ option.icon }}</span>
          {{ t(option.label) }}
        </button>
      </div>
      <p class="settings-note faint">
        {{ t('当前生效：{mode}', { mode: t(resolvedMode === 'dark' ? '暗色' : '亮色') }) }}
        <template v-if="mode === 'auto'">{{ t('（跟随系统）') }}</template>
      </p>
    </div>

    <div class="settings-group">
      <p class="settings-label">{{ t('主色') }}</p>
      <div class="swatches">
        <button
          v-for="preset in presets"
          :key="preset.id"
          type="button"
          class="swatch"
          :class="{ active: accent.toLowerCase() === preset.value.toLowerCase() }"
          :style="{ '--swatch': preset.value }"
          :aria-label="t(preset.label)"
          :title="t(preset.label)"
          @click="setAccent(preset.value)"
        />
      </div>
      <div class="settings-row">
        <label class="settings-label" for="accent-input">{{ t('自定义') }}</label>
        <input
          id="accent-input"
          class="field"
          type="color"
          :value="accent"
          @input="setAccent(($event.target as HTMLInputElement).value)"
        />
        <button type="button" class="btn btn-ghost btn-sm" @click="resetAccent">{{ t('恢复默认') }}</button>
      </div>
    </div>

    <CliGuide v-if="showCliGuide" />
  </div>
</template>

<style scoped>
.settings {
  position: absolute;
  top: calc(100% + 8px);
  right: 0;
  z-index: 30;
  width: min(320px, calc(100vw - 24px));
  padding: var(--space-4);
  display: flex;
  flex-direction: column;
  gap: var(--space-4);
  box-shadow: var(--shadow-pop);
  animation: settings-in 160ms var(--step-easing);
}

@keyframes settings-in {
  from {
    opacity: 0;
    transform: translateY(-4px);
  }
}

.settings-head {
  display: flex;
  align-items: center;
  justify-content: space-between;
}

.settings-head h3 {
  font-size: 15px;
}

.settings-group {
  display: flex;
  flex-direction: column;
  gap: var(--space-2);
}

.settings-label {
  font-size: 12px;
  font-weight: 600;
  color: var(--text-muted);
}

.settings-note {
  font-size: 12px;
}

.segmented {
  display: grid;
  grid-template-columns: repeat(3, 1fr);
  gap: 4px;
  padding: 4px;
  border-radius: var(--radius-md);
  background: var(--surface-muted);
}

.segmented-item {
  display: flex;
  align-items: center;
  justify-content: center;
  gap: 5px;
  padding: 6px 4px;
  border: 0;
  border-radius: calc(var(--radius-md) - 4px);
  background: transparent;
  color: var(--text-muted);
  font-size: 12.5px;
  cursor: pointer;
  transition: background-color 140ms ease, color 140ms ease;
}

.segmented-item.active {
  background: var(--surface);
  color: var(--text);
  box-shadow: var(--shadow-sm);
}

.swatches {
  display: flex;
  gap: 10px;
}

.swatch {
  width: 24px;
  height: 24px;
  border-radius: 50%;
  border: 2px solid transparent;
  background: var(--swatch);
  cursor: pointer;
  transition: transform 140ms ease, box-shadow 140ms ease;
}

.swatch:hover {
  transform: scale(1.1);
}

.swatch.active {
  box-shadow: 0 0 0 2px var(--surface), 0 0 0 4px var(--swatch);
}

.settings-row {
  display: flex;
  align-items: center;
  gap: var(--space-2);
}

.settings-row .field[type='color'] {
  width: 44px;
  height: 30px;
  padding: 2px;
  cursor: pointer;
}

.settings-row .btn {
  margin-left: auto;
}
</style>
