<script setup lang="ts">
import { onMounted } from 'vue'
import StepPanel from '../StepPanel.vue'
import KeywordStats from '../KeywordStats.vue'
import { useKeywords } from '../../composables/useKeywords'
import { headerLabel, useI18n } from '../../i18n'

const { t } = useI18n()

const {
  stats,
  selected,
  suggested,
  skipped,
  reasonText,
  duplicates,
  hasDuplicates,
  ensureDefaults,
  isSelected,
  toggle,
  move,
  useSuggested,
  clearAll,
} = useKeywords()

onMounted(ensureDefaults)
</script>

<template>
<StepPanel :index="2" :title="t('选关键词')" :hint="t('查看列统计，按推荐策略勾选参与匹配的列')">
    <template #aside>
      <span class="chip chip-accent">{{ t('已选 {count} 列', { count: selected.length }) }}</span>
    </template>

    <div v-if="stats.length === 0" class="empty">
      <p>{{ t('还没有花名册数据') }}</p>
      <p class="faint">{{ t('请回到第 1 步上传或粘贴花名册。') }}</p>
    </div>

    <div v-else class="columns">
      <section class="left">
        <div class="strategy">
          <span class="chip chip-accent">{{ t('推荐依据：{reason}', { reason: reasonText }) }}</span>
          <p v-if="skipped.length > 0" class="faint tiny">
            {{ t('已跳过不适合参与匹配的列：{headers}', { headers: skipped.map((item) => headerLabel(item.header)).join('、') }) }}
          </p>
          <p v-if="suggested.length > 0" class="faint tiny">
            {{ t('推荐勾选：{headers}', { headers: suggested.map((item) => headerLabel(item)).join(' → ') }) }}
          </p>
        </div>

        <h3 class="section-title">{{ t('列统计') }}</h3>
        <KeywordStats :stats="stats" :selected="selected" @toggle="toggle" />
        <p class="hint faint">
          {{ t('唯一值越多的列越适合做关键词；非空率低或重复组多，说明这一列容易匹配失败或撞车。') }}
        </p>
      </section>

      <aside class="right">
        <div class="order-head">
          <h3 class="section-title">{{ t('匹配顺序') }}</h3>
          <button
            v-if="suggested.length > 0"
            type="button"
            class="btn btn-accent btn-sm"
            :disabled="selected.length === suggested.length && suggested.every(isSelected)"
            @click="useSuggested"
          >
            {{ t('使用推荐') }}
          </button>
        </div>

        <ol v-if="selected.length > 0" class="order-list">
          <li v-for="(header, index) in selected" :key="header" class="order-item">
            <span class="order-index">{{ index + 1 }}</span>
            <span class="order-name" :title="header">{{ header }}</span>
            <span class="order-actions">
              <button
                type="button"
                class="mini-btn"
                :disabled="index === 0"
                :aria-label="t('上移')"
                :title="t('提高优先级')"
                @click="move(index, index - 1)"
              >
                ↑
              </button>
              <button
                type="button"
                class="mini-btn"
                :disabled="index === selected.length - 1"
                :aria-label="t('下移')"
                :title="t('降低优先级')"
                @click="move(index, index + 1)"
              >
                ↓
              </button>
              <button
                type="button"
                class="mini-btn danger"
                :aria-label="t('移除')"
                :title="t('移除')"
                @click="toggle(header)"
              >
                ✕
              </button>
            </span>
          </li>
        </ol>

        <p v-else class="empty-order faint">{{ t('还没有勾选任何列。至少勾选一列才能继续。') }}</p>

        <div v-if="selected.length > 0" class="order-foot">
          <p class="faint tiny">{{ t('排在前面的列优先参与匹配；前一列对不上时才用下一列。') }}</p>
          <button v-if="selected.length > 0" type="button" class="btn btn-ghost btn-sm" @click="clearAll">
            {{ t('全部取消') }}
          </button>
        </div>

        <div v-if="hasDuplicates" class="warning">
          <p class="warning-title">{{ t('这些取值重复，匹配时会撞车') }}</p>
          <ul class="warning-list">
            <template v-for="group in duplicates" :key="group.header">
              <li v-for="item in group.values" :key="`${group.header}-${item.value}`">
                <span class="chip">{{ headerLabel(group.header) }}</span>
                <span class="dup-value">{{ item.value }}</span>
                <span class="faint tiny">× {{ item.count }}</span>
              </li>
            </template>
          </ul>
          <p class="faint tiny">
            {{ t('重复的取值需要在第 5 步手动指定，或补充更多关键词列来提高区分度。') }}
          </p>
        </div>
      </aside>
    </div>

    <template #footer>
      <div class="footer-left">
        <span v-if="selected.length === 0" class="chip chip-warning">{{ t('至少勾选一个关键词列') }}</span>
        <span v-else class="faint">
          {{ t('匹配顺序：{order}', { order: selected.map((item) => headerLabel(item)).join(' → ') }) }}
        </span>
      </div>
    </template>
  </StepPanel>
</template>

<style scoped>
.columns {
  display: grid;
  grid-template-columns: minmax(0, 1fr) minmax(260px, 320px);
  gap: var(--space-4);
  align-items: start;
}

.left,
.right {
  display: flex;
  flex-direction: column;
  gap: var(--space-2);
  min-width: 0;
}

.strategy {
  display: flex;
  flex-direction: column;
  gap: 3px;
  padding: var(--space-3);
  border: 1px solid color-mix(in srgb, var(--accent) 24%, transparent);
  border-radius: var(--radius-md);
  background: var(--accent-softer);
}

.section-title {
  font-size: 13px;
  font-weight: 650;
  color: var(--text-muted);
  letter-spacing: 0.02em;
}

.hint {
  font-size: 12px;
  line-height: 1.55;
  padding-top: var(--space-1);
}

.order-head {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: var(--space-2);
}

.order-list {
  list-style: none;
  margin: 0;
  padding: 0;
  display: flex;
  flex-direction: column;
  gap: 6px;
}

.order-item {
  display: flex;
  align-items: center;
  gap: var(--space-2);
  padding: 7px 10px;
  border: 1px solid var(--border);
  border-radius: var(--radius-sm);
  background: var(--surface);
}

.order-index {
  display: grid;
  place-items: center;
  width: 20px;
  height: 20px;
  flex: none;
  border-radius: 50%;
  background: var(--accent-soft);
  color: var(--accent);
  font-size: 11px;
  font-weight: 700;
}

.order-name {
  flex: 1;
  min-width: 0;
  font-size: 13px;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.order-actions {
  display: flex;
  gap: 2px;
}

.mini-btn {
  width: 22px;
  height: 22px;
  display: grid;
  place-items: center;
  border: 1px solid var(--border);
  border-radius: 6px;
  background: var(--surface);
  color: var(--text-muted);
  font-size: 11px;
  cursor: pointer;
  transition: background-color 120ms ease, color 120ms ease, border-color 120ms ease;
}

.mini-btn:hover:not(:disabled) {
  background: var(--surface-muted);
  color: var(--text);
}

.mini-btn:disabled {
  opacity: 0.4;
  cursor: not-allowed;
}

.mini-btn.danger:hover:not(:disabled) {
  color: var(--danger);
  border-color: color-mix(in srgb, var(--danger) 35%, transparent);
}

.empty-order {
  padding: var(--space-4);
  border: 1px dashed var(--border-strong);
  border-radius: var(--radius-md);
  font-size: 12.5px;
  text-align: center;
}

.order-foot {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: var(--space-2);
}

.tiny {
  font-size: 11.5px;
}

.warning {
  display: flex;
  flex-direction: column;
  gap: 6px;
  padding: var(--space-3);
  border-radius: var(--radius-md);
  border: 1px solid color-mix(in srgb, var(--warning) 28%, transparent);
  background: var(--warning-soft);
}

.warning-title {
  font-size: 12.5px;
  font-weight: 650;
  color: var(--warning);
}

.warning-list {
  list-style: none;
  margin: 0;
  padding: 0;
  display: flex;
  flex-direction: column;
  gap: 3px;
  font-size: 12px;
}

.warning-list li {
  display: flex;
  align-items: center;
  gap: 6px;
}

.dup-value {
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.empty {
  padding: var(--space-6);
  border: 1px dashed var(--border-strong);
  border-radius: var(--radius-md);
  text-align: center;
}

.empty p:first-child {
  font-weight: 600;
}

.footer-left {
  display: flex;
  align-items: center;
  gap: var(--space-2);
  min-width: 0;
}

@media (max-width: 720px) {
  .columns {
    grid-template-columns: minmax(0, 1fr);
  }
}
</style>
