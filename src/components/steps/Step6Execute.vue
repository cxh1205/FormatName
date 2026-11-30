<script setup lang="ts">
import StepPanel from '../StepPanel.vue'
</script>

<template>
  <StepPanel :index="6" title="执行" hint="执行重命名，或复制终端命令">
    <div class="placeholder">
      <p class="placeholder-title">桌面端执行 / 网页端生成命令</p>
      <p class="faint">桌面端显示重命名摘要与“执行”按钮；网页端显示平台切换和可复制的命令文本。第 10 个提交实现。</p>
    </div>
    <template #footer>
      <span class="chip">第 6 步不显示“下一步”</span>
    </template>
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
