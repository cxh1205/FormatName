<script setup lang="ts">
/** 六个步骤共用的面板外壳：序号、标题、说明、右上的附加区、底部操作区。 */
defineProps<{
  index: number
  title: string
  hint: string
}>()
</script>

<template>
  <section class="panel card">
    <header class="panel-head">
      <div class="panel-heading">
        <span class="panel-index">{{ String(index).padStart(2, '0') }}</span>
        <div class="panel-text">
          <h2>{{ title }}</h2>
          <p class="muted">{{ hint }}</p>
        </div>
      </div>
      <div v-if="$slots.aside" class="panel-aside">
        <slot name="aside" />
      </div>
    </header>

    <div class="panel-body">
      <slot />
    </div>

    <footer v-if="$slots.footer" class="panel-foot">
      <slot name="footer" />
    </footer>
  </section>
</template>

<style scoped>
.panel {
  padding: var(--space-6);
  display: flex;
  flex-direction: column;
  gap: var(--space-5);
}

.panel-head {
  display: flex;
  align-items: flex-start;
  justify-content: space-between;
  gap: var(--space-4);
  flex-wrap: wrap;
}

.panel-heading {
  display: flex;
  align-items: flex-start;
  gap: var(--space-3);
}

.panel-index {
  padding-top: 2px;
  font-size: 12px;
  font-weight: 700;
  letter-spacing: 0.08em;
  color: var(--accent);
  font-variant-numeric: tabular-nums;
}

.panel-text h2 {
  font-size: 19px;
}

.panel-text p {
  margin-top: 2px;
  font-size: 13.5px;
}

.panel-body {
  display: flex;
  flex-direction: column;
  gap: var(--space-4);
}

.panel-foot {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: var(--space-3);
  flex-wrap: wrap;
  padding-top: var(--space-4);
  border-top: 1px dashed var(--border);
}

@media (max-width: 640px) {
  .panel {
    padding: var(--space-4);
  }
}
</style>
