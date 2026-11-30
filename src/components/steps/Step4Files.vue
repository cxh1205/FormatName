<script setup lang="ts">
import StepPanel from '../StepPanel.vue'
</script>

<template>
  <StepPanel :index="4" title="文件清单" hint="确认要重命名的文件">
    <div class="placeholder">
      <p class="placeholder-title">按平台显示两种输入形态</p>
      <p class="faint">
        桌面端选择作业文件夹后可列出文件；网页端粘贴文件名列表（浏览器不允许网页列目录）。第 7 个提交实现。
      </p>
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
