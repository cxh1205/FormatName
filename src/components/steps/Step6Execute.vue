<script setup lang="ts">
import { ref } from 'vue'
import StepPanel from '../StepPanel.vue'
import CommandPanel from '../CommandPanel.vue'
import { useExecution } from '../../composables/useExecution'
import { useFileSource } from '../../composables/useFileSource'
import { copyText } from '../../engine/shared/clipboard'
import { useI18n } from '../../i18n'
import { messageOf } from '../../i18n/messages'

const { t } = useI18n()

/** 核心只返回码，界面按 spec/messages 映射文案。 */
function problemText(problem: { code: string; fileName?: string }): string {
  return messageOf('problem', problem.code, { target: problem.fileName ?? '' })
}

/** 核心只返回码，界面按 spec/messages 映射文案。 */
function failureText(failure: { code: string }): string {
  return messageOf('failure', failure.code)
}

const {
  pairs,
  problems,
  duplicateCount,
  executable,
  folderPath,
  commands,
  rollbackCommands,
  running,
  report,
  executeError,
  execute,
  clearReport,
  rollbackRunning,
  rollbackReport,
  rollbackError,
  executeRollback,
  clearRollbackReport,
} = useExecution()

const { reload } = useFileSource()

const rollbackCopied = ref(false)

async function reloadAfterRename(): Promise<void> {
  clearReport()
  await reload()
}

async function copyRollback(): Promise<void> {
  try {
    await copyText(rollbackCommands.value)
    rollbackCopied.value = true
    window.setTimeout(() => {
      rollbackCopied.value = false
    }, 2000)
  } catch {
    // 复制失败时保持按钮原状，用户也可以手动选中命令
  }
}

async function reloadAfterRollback(): Promise<void> {
  clearRollbackReport()
  clearReport()
  await reload()
}
</script>

<template>
<StepPanel :index="6" :title="t('改文件名')" :hint="t('执行重命名，或复制终端命令')">
    <template #aside>
      <span class="chip" :class="problems.length === 0 && pairs.length > 0 ? 'chip-success' : 'chip-warning'">
        {{ t('{count} 个文件待改名', { count: pairs.length }) }}
      </span>
    </template>

    <div v-if="problems.length > 0" class="problems">
      <p class="problems-title">{{ t('有 {count} 个问题需要先解决', { count: problems.length }) }}</p>
      <ul class="problem-list">
        <li v-for="problem in problems.slice(0, 8)" :key="problem.fileName">
          <span class="problem-file" :title="problem.fileName">{{ problem.fileName }}</span>
          <span class="faint">{{ problemText(problem) }}</span>
        </li>
      </ul>
      <p v-if="problems.length > 8" class="faint tiny">{{ t('还有 {count} 个问题未显示。', { count: problems.length - 8 }) }}</p>
    </div>

    <!-- 桌面端：直接执行 -->
    <section v-if="executable" class="execute-pane">
      <div class="row">
        <span class="chip">{{ folderPath || t('未选择文件夹') }}</span>
        <span v-if="duplicateCount > 0" class="chip chip-accent">
          {{ t('自动编号 {count} 个重名', { count: duplicateCount }) }}
        </span>
        <span class="faint tiny">{{ t('改名结果会写入状态目录下的 rename-manifest JSON，便于回查。') }}</span>
      </div>

      <div class="plan">
        <div v-if="pairs.length === 0" class="empty faint">{{ t('没有需要改名的文件。') }}</div>
        <ul v-else class="plan-list">
          <li v-for="pair in pairs" :key="pair.from" class="plan-item">
            <span class="plan-from" :title="pair.from">{{ pair.from }}</span>
            <span class="plan-to" :title="pair.to">{{ pair.to }}</span>
          </li>
        </ul>
      </div>

      <div class="row">
        <button
          type="button"
          class="btn btn-primary"
          :disabled="running || problems.length > 0 || pairs.length === 0 || !folderPath"
          @click="execute"
        >
          {{ running ? t('执行中…') : t('执行重命名（{count}）', { count: pairs.length }) }}
        </button>
        <button v-if="report" type="button" class="btn" @click="reloadAfterRename">{{ t('重新读取文件夹') }}</button>
      </div>

      <p v-if="executeError" class="alert" role="alert">{{ executeError }}</p>

      <div v-if="report" class="report" :class="{ partial: report.failures.length > 0 }">
        <p class="report-title">
          {{ t('成功 {count} 个', { count: report.renamed }) }}<template v-if="report.failures.length > 0">
            {{ t('，失败 {count} 个', { count: report.failures.length }) }}</template
          >
        </p>
        <ul v-if="report.failures.length > 0" class="failure-list">
          <li v-for="failure in report.failures" :key="failure.from">
            <span class="plan-from">{{ failure.from }}</span>
            <span class="faint">：{{ failureText(failure) }}</span>
          </li>
        </ul>
        <p v-if="report.manifestPath" class="faint tiny mono">manifest：{{ report.manifestPath }}</p>
      </div>

      <!-- 桌面端回退按钮收在折叠区，避免误触 -->
      <details class="rollback-card">
        <summary>{{ t('回退（撤销本次重命名）') }}</summary>
        <div class="rollback-body">
          <p class="faint tiny">
            {{ t('如果刚才的结果不对，可以按反向计划把文件改回原名；回退同样会写 manifest。') }}
          </p>
          <div class="row">
            <button
              type="button"
              class="btn btn-sm"
              :disabled="rollbackRunning || !report || pairs.length === 0"
              @click="executeRollback"
            >
              {{ rollbackRunning ? t('回退中…') : t('撤销本次重命名') }}
            </button>
            <button v-if="rollbackReport" type="button" class="btn btn-ghost btn-sm" @click="reloadAfterRollback">
              重新读取文件夹
            </button>
          </div>
          <p v-if="rollbackError" class="alert" role="alert">{{ rollbackError }}</p>
          <div v-if="rollbackReport" class="report" :class="{ partial: rollbackReport.failures.length > 0 }">
            <p class="report-title">
              {{ t('回退成功 {count} 个', { count: rollbackReport.renamed }) }}<template v-if="rollbackReport.failures.length > 0">
                {{ t('，失败 {count} 个', { count: rollbackReport.failures.length }) }}</template
              >
            </p>
            <ul v-if="rollbackReport.failures.length > 0" class="failure-list">
              <li v-for="failure in rollbackReport.failures" :key="failure.from">
                <span class="plan-from">{{ failure.from }}</span>
                <span class="faint">：{{ failureText(failure) }}</span>
              </li>
            </ul>
          </div>
        </div>
      </details>
    </section>

    <!-- 网页端：生成命令 -->
    <section v-else class="command-pane">
      <p class="hint faint">
        {{ t('网页端不执行重命名。请先按「如何打开终端」的提示在作业文件夹里打开终端，再粘贴下面的命令。') }}
      </p>

      <CommandPanel
        :commands="commands"
        :title="t('重命名命令')"
        :hint="t('命令里的引号已按所选终端处理；每条命令对应一个文件。')"
      />

      <span class="faint tiny">{{ t('共 {count} 条命令；切换命令格式后会自动记住选择。', { count: pairs.length }) }}</span>

      <!-- 网页端回退命令：可展开，避免一上来就干扰视线 -->
      <details class="rollback-card" data-testid="rollback-card">
        <summary>{{ t('回退命令（万一改错了）') }}</summary>
        <div class="rollback-body">
          <p class="faint tiny">
            {{ t('在同一个作业文件夹执行下面的反向命令，可以把文件名改回原来的样子。') }}
          </p>
          <pre class="rollback-commands" data-testid="rollback-commands">{{ rollbackCommands || t('（还没有可生成的命令）') }}</pre>
          <div class="row">
            <button
              type="button"
              class="btn btn-sm"
              :disabled="rollbackCommands === ''"
              @click="copyRollback"
            >
              {{ rollbackCopied ? t('已复制') : t('复制回退命令') }}
            </button>
          </div>
        </div>
      </details>
    </section>

    <template #footer>
      <span class="chip">{{ t('第 6 步不显示“下一步”') }}</span>
      <span class="faint tiny">
        {{ executable ? t('执行后仍可回到第 4 步刷新文件清单。') : t('复制命令后可在任意平台的终端执行。') }}
      </span>
    </template>
  </StepPanel>
</template>

<style scoped>
.problems {
  display: flex;
  flex-direction: column;
  gap: 6px;
  padding: var(--space-3) var(--space-4);
  border-radius: var(--radius-md);
  border: 1px solid color-mix(in srgb, var(--warning) 28%, transparent);
  background: var(--warning-soft);
}

.problems-title {
  font-size: 13px;
  font-weight: 650;
  color: var(--warning);
}

.problem-list {
  list-style: none;
  margin: 0;
  padding: 0;
  display: flex;
  flex-direction: column;
  gap: 4px;
  font-size: 12.5px;
}

.problem-list li {
  display: flex;
  gap: 8px;
  min-width: 0;
}

.problem-file {
  flex: none;
  max-width: 45%;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
  font-family: var(--font-mono);
}

.execute-pane,
.command-pane {
  display: flex;
  flex-direction: column;
  gap: var(--space-3);
}

.row {
  display: flex;
  align-items: center;
  gap: var(--space-2);
  flex-wrap: wrap;
}

.plan {
  border: 1px solid var(--border);
  border-radius: var(--radius-md);
  background: var(--surface);
  overflow: hidden;
}

.plan-list {
  list-style: none;
  margin: 0;
  padding: 4px;
  max-height: 320px;
  overflow: auto;
  display: flex;
  flex-direction: column;
  gap: 2px;
}

.plan-item {
  display: flex;
  align-items: center;
  gap: 8px;
  padding: 6px 8px;
  border-radius: var(--radius-sm);
  font-size: 12.5px;
}

.plan-item:nth-child(odd) {
  background: var(--surface-hover);
}

.plan-from,
.plan-to {
  min-width: 0;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}

/* 旧名红色删除线，新名绿色加粗，和映射页保持一致 */
.plan-from {
  flex: 1;
  color: var(--danger);
  text-decoration: line-through;
  text-decoration-color: color-mix(in srgb, var(--danger) 65%, transparent);
}

.plan-arrow {
  flex: none;
  font-size: 11px;
  line-height: 1;
  opacity: 0.85;
}

.plan-to {
  flex: 1;
  font-family: var(--font-mono);
  color: var(--success);
  font-weight: 700;
}

.empty {
  padding: var(--space-4);
  text-align: center;
  font-size: 13px;
}

.alert {
  padding: 8px 12px;
  border-radius: var(--radius-sm);
  border: 1px solid color-mix(in srgb, var(--danger) 30%, transparent);
  background: var(--danger-soft);
  color: var(--danger);
  font-size: 13px;
}

.report {
  padding: var(--space-3) var(--space-4);
  border-radius: var(--radius-md);
  border: 1px solid color-mix(in srgb, var(--success) 30%, transparent);
  background: var(--success-soft);
}

.report.partial {
  border-color: color-mix(in srgb, var(--warning) 30%, transparent);
  background: var(--warning-soft);
}

.report-title {
  font-size: 13px;
  font-weight: 650;
}

.failure-list {
  list-style: none;
  margin: 6px 0 0;
  padding: 0;
  display: flex;
  flex-direction: column;
  gap: 3px;
  font-size: 12px;
}

.failure-list li {
  display: flex;
  gap: 6px;
  min-width: 0;
}

.mono {
  font-family: var(--font-mono);
  margin-top: 6px;
  overflow-wrap: anywhere;
}

.hint {
  font-size: 12.5px;
  line-height: 1.6;
}

/* 回退区域：默认折叠，展开后与命令面板保持同一套视觉 */
.rollback-card {
  border: 1px solid var(--border);
  border-radius: var(--radius-md);
  background: var(--surface-muted);
  overflow: hidden;
}

.rollback-card > summary {
  padding: 9px 12px;
  color: var(--text-muted);
  font-size: 12.5px;
  font-weight: 650;
  cursor: pointer;
  user-select: none;
}

.rollback-card[open] > summary {
  border-bottom: 1px solid var(--border);
  color: var(--text);
}

.rollback-body {
  display: flex;
  flex-direction: column;
  gap: var(--space-2);
  padding: var(--space-3);
}

.rollback-commands {
  margin: 0;
  padding: var(--space-3);
  border: 1px solid var(--border);
  border-radius: var(--radius-sm);
  background: var(--surface);
  font-family: var(--font-mono);
  font-size: 12.5px;
  line-height: 1.7;
  max-height: 220px;
  overflow: auto;
  white-space: pre;
}

.tiny {
  font-size: 11.5px;
}
</style>
