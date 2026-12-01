<script setup lang="ts">
import StepPanel from '../StepPanel.vue'
import { useExecution } from '../../composables/useExecution'
import { useFileSource } from '../../composables/useFileSource'

const {
  pairs,
  problems,
  executable,
  folderPath,
  platform,
  platforms,
  platformLabel,
  commands,
  copied,
  copyError,
  copyCommands,
  running,
  report,
  executeError,
  execute,
  clearReport,
} = useExecution()

const { reload } = useFileSource()

async function reloadAfterRename(): Promise<void> {
  clearReport()
  await reload()
}
</script>

<template>
  <StepPanel :index="6" title="执行" hint="执行重命名，或复制终端命令">
    <template #aside>
      <span class="chip" :class="problems.length === 0 && pairs.length > 0 ? 'chip-success' : 'chip-warning'">
        {{ pairs.length }} 个文件待改名
      </span>
    </template>

    <div v-if="problems.length > 0" class="problems">
      <p class="problems-title">有 {{ problems.length }} 个问题需要先解决</p>
      <ul class="problem-list">
        <li v-for="problem in problems.slice(0, 8)" :key="problem.fileName">
          <span class="problem-file" :title="problem.fileName">{{ problem.fileName }}</span>
          <span class="faint">{{ problem.reason }}</span>
        </li>
      </ul>
      <p v-if="problems.length > 8" class="faint tiny">还有 {{ problems.length - 8 }} 个问题未显示。</p>
    </div>

    <!-- 桌面端：直接执行 -->
    <section v-if="executable" class="execute-pane">
      <div class="row">
        <span class="chip">{{ folderPath || '未选择文件夹' }}</span>
        <span class="faint tiny">改名结果会写入状态目录下的 rename-manifest JSON，便于回查。</span>
      </div>

      <div class="plan">
        <div v-if="pairs.length === 0" class="empty faint">没有需要改名的文件。</div>
        <ul v-else class="plan-list">
          <li v-for="pair in pairs" :key="pair.from" class="plan-item">
            <span class="plan-from" :title="pair.from">{{ pair.from }}</span>
            <span class="plan-arrow" aria-hidden="true">→</span>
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
          {{ running ? '执行中…' : `执行重命名（${pairs.length}）` }}
        </button>
        <button v-if="report" type="button" class="btn" @click="reloadAfterRename">重新读取文件夹</button>
      </div>

      <p v-if="executeError" class="alert" role="alert">{{ executeError }}</p>

      <div v-if="report" class="report" :class="{ partial: report.failures.length > 0 }">
        <p class="report-title">
          成功 {{ report.renamed }} 个<template v-if="report.failures.length > 0">
            ，失败 {{ report.failures.length }} 个</template
          >
        </p>
        <ul v-if="report.failures.length > 0" class="failure-list">
          <li v-for="failure in report.failures" :key="failure.from">
            <span class="plan-from">{{ failure.from }}</span>
            <span class="faint">：{{ failure.reason }}</span>
          </li>
        </ul>
        <p v-if="report.manifestPath" class="faint tiny mono">manifest：{{ report.manifestPath }}</p>
      </div>
    </section>

    <!-- 网页端：生成命令 -->
    <section v-else class="command-pane">
      <div class="platforms" role="tablist" aria-label="选择目标平台">
        <button
          v-for="option in platforms"
          :key="option.value"
          type="button"
          role="tab"
          class="platform-tab"
          :class="{ active: platform === option.value }"
          :aria-selected="platform === option.value"
          @click="platform = option.value"
        >
          {{ option.label }}
        </button>
      </div>

      <p class="hint faint">
        网页端不执行重命名。请先在终端里 <code>cd</code> 到作业文件夹，再粘贴下面的命令。
        命令里的引号已处理好中文与空格。
      </p>

      <pre class="commands" data-testid="commands">{{ commands || '（还没有可生成的命令）' }}</pre>

      <div class="row">
        <button type="button" class="btn btn-primary" :disabled="commands === ''" @click="copyCommands">
          {{ copied ? '已复制' : '复制全部' }}
        </button>
        <span class="faint tiny">共 {{ pairs.length }} 条命令 · 目标平台 {{ platformLabel }}</span>
      </div>

      <p v-if="copyError" class="alert" role="alert">{{ copyError }}</p>
    </section>

    <template #footer>
      <span class="chip">第 6 步不显示“下一步”</span>
      <span class="faint tiny">
        {{ executable ? '执行后仍可回到第 4 步刷新文件清单。' : '复制命令后可在任意平台的终端执行。' }}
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

.plan-from {
  flex: 1;
  color: var(--text-muted);
  text-decoration: line-through;
  text-decoration-color: color-mix(in srgb, var(--text-faint) 60%, transparent);
}

.plan-arrow {
  flex: none;
  color: var(--text-faint);
}

.plan-to {
  flex: 1;
  font-family: var(--font-mono);
  color: var(--accent);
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

.platforms {
  display: inline-flex;
  gap: 2px;
  padding: 3px;
  border-radius: var(--radius-md);
  background: var(--surface-muted);
  align-self: flex-start;
}

.platform-tab {
  padding: 5px 12px;
  border: 0;
  border-radius: 7px;
  background: transparent;
  color: var(--text-muted);
  font-size: 12.5px;
  cursor: pointer;
  transition: background-color 120ms ease, color 120ms ease;
}

.platform-tab.active {
  background: var(--surface);
  color: var(--text);
  box-shadow: var(--shadow-sm);
}

.commands {
  margin: 0;
  padding: var(--space-3) var(--space-4);
  border: 1px solid var(--border);
  border-radius: var(--radius-md);
  background: var(--surface-muted);
  font-family: var(--font-mono);
  font-size: 12.5px;
  line-height: 1.7;
  max-height: 280px;
  overflow: auto;
  white-space: pre;
}

.hint code {
  padding: 1px 5px;
  border-radius: 4px;
  background: var(--surface-muted);
}

.tiny {
  font-size: 11.5px;
}

.footer-left {
  display: flex;
  align-items: center;
  gap: var(--space-2);
}
</style>
