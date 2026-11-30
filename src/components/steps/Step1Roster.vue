<script setup lang="ts">
import StepPanel from '../StepPanel.vue'
</script>

<template>
  <StepPanel :index="1" title="花名册" hint="上传或粘贴花名册，确认表头">
    <div class="placeholder">
      <p class="placeholder-title">三种输入方式即将出现在这里</p>
      <p class="faint">上传文件 / 粘贴 CSV / 粘贴 Excel 内容，解析后确认表头。解析逻辑在第 4 个提交实现。</p>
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
