<script setup lang="ts">
import StepPanel from '../StepPanel.vue'
</script>

<template>
  <StepPanel :index="5" title="映射" hint="把文件逐一对应到花名册的学生">
    <div class="placeholder">
      <p class="placeholder-title">文件名匹配与映射队列</p>
      <p class="faint">左侧未匹配 / 重复文件，右侧可搜索的学生列表。3.0 只基于文件名匹配，不做内容识别。</p>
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
