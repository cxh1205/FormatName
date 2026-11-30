<script setup lang="ts">
import StepPanel from '../StepPanel.vue'
</script>

<template>
  <StepPanel :index="3" title="格式" hint="拖拽编排命名格式，分隔符是独立元素">
    <div class="placeholder">
      <p class="placeholder-title">可拖拽的格式编排</p>
      <p class="faint">字段与分隔符都是列表中的独立元素，拖动时有 180ms 的避让动画。编排逻辑在第 6 个提交实现。</p>
    </div>
  </StepPanel>
</template>

<style scoped>
.placeholder {
  display: flex;
  flex-direction: column;
  gap: 6px;
  padding: var(--space-6);
  border: 1px dashed var(--border-strong);
  border-radius: var(--radius-md);
  background: var(--surface-hover);
  text-align: center;
}

.placeholder-title {
  font-weight: 600;
}

.placeholder p:last-child {
  font-size: 13px;
}
</style>
