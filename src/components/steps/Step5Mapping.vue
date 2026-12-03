<script setup lang="ts">
import StepPanel from '../StepPanel.vue'
import MappingQueue from '../MappingQueue.vue'
import { useAnalysis } from '../../composables/useAnalysis'
import { t } from '../../i18n'

const { stats } = useAnalysis()
</script>

<template>
<StepPanel :index="5" :title="t('对新旧名')" :hint="t('把每个文件对应到学生，核对新旧名称')">
    <template #aside>
      <span class="chip" :class="stats.pending === 0 && stats.total > 0 ? 'chip-success' : 'chip-warning'">
        {{ t('{mapped} / {total} 已映射', { mapped: stats.mapped, total: stats.total }) }}
      </span>
    </template>

    <MappingQueue />

    <template #footer>
      <div class="footer-left">
        <span v-if="stats.pending > 0" class="chip chip-warning">
          {{ t('还有 {count} 个文件未映射', { count: stats.pending }) }}
        </span>
        <span v-else-if="stats.total > 0" class="chip chip-success">{{ t('映射完成，可以继续') }}</span>
        <span v-else class="chip">{{ t('还没有文件清单') }}</span>
      </div>
      <span class="faint tiny">{{ t('3.0 只做文件名匹配，不读取文件内容。') }}</span>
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
