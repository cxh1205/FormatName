<script setup lang="ts">
import StepPanel from '../StepPanel.vue'
import MappingQueue from '../MappingQueue.vue'
import { useAnalysis } from '../../composables/useAnalysis'

const { stats } = useAnalysis()
</script>

<template>
<StepPanel :index="5" title="对新旧名" hint="把每个文件对应到学生，核对新旧名称">
    <template #aside>
      <span class="chip" :class="stats.pending === 0 && stats.total > 0 ? 'chip-success' : 'chip-warning'">
        {{ stats.mapped }} / {{ stats.total }} 已映射
      </span>
    </template>

    <MappingQueue />

    <template #footer>
      <div class="footer-left">
        <span v-if="stats.pending > 0" class="chip chip-warning">
          还有 {{ stats.pending }} 个文件未映射
        </span>
        <span v-else-if="stats.total > 0" class="chip chip-success">映射完成，可以继续</span>
        <span v-else class="chip">还没有文件清单</span>
      </div>
      <span class="faint tiny">3.0 只做文件名匹配，不读取文件内容。</span>
    </template>
  </StepPanel>
</template>

<style scoped>
.footer-left {
  display: flex;
  align-items: center;
  gap: var(--space-2);
}

.tiny {
  font-size: 11.5px;
}
</style>
