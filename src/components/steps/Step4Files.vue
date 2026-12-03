<script setup lang="ts">
import StepPanel from '../StepPanel.vue'
import FileSourceInput from '../FileSourceInput.vue'
import { useFileSource } from '../../composables/useFileSource'
import { t } from '../../i18n'
const { desktop, entries, hasEntries } = useFileSource()
</script>

<template>
<StepPanel :index="4" :title="t('列文件名')" :hint="t('确认要重命名的文件')">
    <template #aside>
      <span class="chip" :class="hasEntries ? 'chip-accent' : ''">
        {{ hasEntries ? t('{count} 个文件', { count: entries.length }) : t('暂无文件') }}
      </span>
    </template>

    <FileSourceInput />

    <template #footer>
      <div class="footer-left">
        <span class="chip">{{ desktop ? t('来源：桌面文件夹') : t('来源：网页粘贴') }}</span>
        <span v-if="!hasEntries" class="chip chip-warning">
          {{ desktop ? t('请先选择作业文件夹') : t('请粘贴文件名列表') }}
        </span>
      </div>
      <span class="faint tiny">{{ t('更换文件来源会清空第 5–6 步的映射，花名册与格式保留。') }}</span>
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
