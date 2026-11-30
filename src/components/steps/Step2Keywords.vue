<script setup lang="ts">
import StepPanel from '../StepPanel.vue'
</script>

<template>
  <StepPanel :index="2" title="关键字" hint="查看每列的统计信息，勾选参与匹配的列">
    <div class="placeholder">
      <p class="placeholder-title">统计卡片与匹配顺序预览</p>
      <p class="faint">左侧显示非空率、唯一值数量、重复组数，右侧是匹配顺序。统计逻辑在第 5 个提交实现。</p>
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
