<script setup lang="ts">
import { computed, ref } from 'vue'
import { onClickOutside } from '@vueuse/core'
import { shellGroups, shellLabel, type ShellKind } from '../lib/ui/shell'
import { useShell } from '../composables/useShell'
import { t } from '../i18n'

const { active, visible, select } = useShell()

const open = ref(false)
const root = ref<HTMLElement | null>(null)
const groups = computed(() => shellGroups())

onClickOutside(root, () => {
  open.value = false
})

function choose(kind: ShellKind): void {
  select(kind)
  open.value = false
}
</script>

<template>
  <div ref="root" class="shell-tabs">
    <div class="tablist" role="tablist" :aria-label="t('命令格式')">
      <button
        v-for="kind in visible"
        :key="kind"
        type="button"
        role="tab"
        class="tab"
        :class="{ active: kind === active }"
        :aria-selected="kind === active"
        @click="select(kind)"
      >
        {{ shellLabel(kind) }}
      </button>
      <button
        type="button"
        class="menu-btn"
        aria-haspopup="menu"
        :aria-expanded="open"
        :title="t('其他命令格式')"
        @click.stop="open = !open"
      >
        ⋯
      </button>
    </div>

    <div v-if="open" class="menu" role="menu">
      <p class="menu-title">{{ t('选择命令格式') }}</p>
      <template v-for="group in groups" :key="group.label">
        <p class="menu-group">{{ t(group.label) }}</p>
        <button
          v-for="option in group.options"
          :key="option.kind"
          type="button"
          class="menu-item"
          role="menuitemradio"
          :aria-checked="option.kind === active"
          @click="choose(option.kind)"
        >
          <span>{{ option.label }}</span>
          <span v-if="option.kind === active" class="check" aria-hidden="true">✓</span>
        </button>
      </template>
    </div>
  </div>
</template>

<style scoped>
.shell-tabs {
  position: relative;
  display: inline-flex;
}

.tablist {
  display: inline-flex;
  align-items: center;
  gap: 2px;
  padding: 3px;
  border-radius: var(--radius-md);
  background: var(--surface-muted);
}

.tab {
  padding: 5px 11px;
  border: 0;
  border-radius: 7px;
  background: transparent;
  color: var(--text-muted);
  font-size: 12.5px;
  white-space: nowrap;
  cursor: pointer;
  transition: background-color 120ms ease, color 120ms ease;
}

.tab:hover {
  color: var(--text);
}

.tab.active {
  background: var(--surface);
  color: var(--text);
  box-shadow: var(--shadow-sm);
}

.menu-btn {
  display: grid;
  place-items: center;
  width: 26px;
  height: 26px;
  border: 1px solid var(--border);
  border-radius: 6px;
  background: var(--surface-muted);
  color: var(--text-muted);
  font-size: 14px;
  line-height: 1;
  cursor: pointer;
}

.menu-btn:hover,
.menu-btn[aria-expanded='true'] {
  background: var(--surface);
  border-color: var(--border-strong);
  color: var(--text);
}

.menu {
  position: absolute;
  top: calc(100% + 6px);
  right: 0;
  z-index: 40;
  min-width: 190px;
  padding: 6px;
  border: 1px solid var(--border);
  border-radius: var(--radius-md);
  background: var(--surface);
  box-shadow: var(--shadow-pop);
  animation: menu-in 140ms var(--step-easing);
}

@keyframes menu-in {
  from {
    opacity: 0;
    transform: translateY(-4px);
  }
}

.menu-title {
  padding: 4px 8px;
  font-size: 11px;
  font-weight: 650;
  color: var(--text-faint);
}

.menu-group {
  padding: 4px 8px 2px;
  font-size: 11px;
  color: var(--text-faint);
}

.menu-item {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: var(--space-2);
  width: 100%;
  padding: 6px 8px;
  border: 0;
  border-radius: var(--radius-sm);
  background: transparent;
  color: var(--text);
  font-size: 12.5px;
  text-align: left;
  cursor: pointer;
}

.menu-item:hover {
  background: var(--surface-muted);
}

.menu-item[aria-checked='true'] {
  color: var(--accent);
  font-weight: 600;
}

.check {
  font-size: 11px;
}
</style>
