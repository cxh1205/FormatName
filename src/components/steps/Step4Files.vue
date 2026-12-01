<script setup lang="ts">
import StepPanel from '../StepPanel.vue'
import FileSourceInput from '../FileSourceInput.vue'
import { useFileSource } from '../../composables/useFileSource'

const { desktop, entries, hasEntries } = useFileSource()
</script>

<template>
  <StepPanel :index="4" title="文件清单" hint="确认要重命名的文件">
    <template #aside>
      <span class="chip" :class="hasEntries ? 'chip-accent' : ''">
        {{ hasEntries ? `${entries.length} 个文件` : '暂无文件' }}
      </span>
    </template>

    <FileSourceInput />

    <template #footer>
      <div class="footer-left">
        <span class="chip">{{ desktop ? '来源：桌面文件夹' : '来源：网页粘贴' }}</span>
        <span v-if="!hasEntries" class="chip chip-warning">
          {{ desktop ? '请先选择作业文件夹' : '请粘贴文件名列表' }}
        </span>
      </div>
      <span class="faint tiny">更换文件来源会清空第 5–6 步的映射，花名册与格式保留。</span>
    </template>
  </StepPanel>
</template>

<style scoped>
.footer-left {
  display: flex;
  align-items: center;
  gap: var(--space-2);
  flex-wrap: wrap;
}

.tiny {
  font-size: 11.5px;
}
</style>
