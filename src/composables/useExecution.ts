import { computed, ref } from 'vue'
import { canExecuteRename, renameFiles } from '../lib/backend'
import { buildRenamePlan } from '../lib/renamePlan'
import { generateRenameCommands } from '../lib/shell'
import type { RenameReport } from '../lib/types'
import { useShell } from './useShell'
import { useWorkflow } from './useWorkflow'

/**
 * 第 6 步：桌面端执行重命名，网页端生成命令。
 *
 * 两边共用同一份 RenamePlan，避免「网页复制出的命令」和「桌面真执行的改名」
 * 出现两套逻辑。命令格式由 useShell 决定（PowerShell / CMD / Git Bash / bash）。
 */
export function useExecution() {
  const { state } = useWorkflow()
  const { active: shell } = useShell()

  const planResult = computed(() =>
    buildRenamePlan(
      state.fileSource.entries,
      state.mappings,
      state.roster,
      state.formatSegments,
    ),
  )

  const pairs = computed(() => planResult.value.pairs)
  const problems = computed(() => planResult.value.problems)
  /** 因重名被自动编号的文件数。 */
  const duplicateCount = computed(() => planResult.value.duplicateCount)
  const executable = canExecuteRename()
  const folderPath = computed(() => state.fileSource.folderPath ?? '')

  const commands = computed(() => generateRenameCommands({ pairs: pairs.value }, shell.value))

  /** 反向计划：把新名字改回原名。 */
  const rollbackPairs = computed(() =>
    pairs.value.map((pair) => ({ from: pair.to, to: pair.from })),
  )

  /** Web 端可复制的回退命令。 */
  const rollbackCommands = computed(() =>
    generateRenameCommands({ pairs: rollbackPairs.value }, shell.value),
  )

  const running = ref(false)
  const report = ref<RenameReport | null>(null)
  const executeError = ref<string | null>(null)

  const rollbackRunning = ref(false)
  const rollbackReport = ref<RenameReport | null>(null)
  const rollbackError = ref<string | null>(null)

  async function execute(): Promise<void> {
    if (!executable) {
      executeError.value = 'Web 端不执行重命名，请复制命令到终端运行'
      return
    }
    if (folderPath.value === '') {
      executeError.value = '还没有选择作业文件夹，请回到第 4 步'
      return
    }
    if (problems.value.length > 0) {
      executeError.value = '还有未解决的问题，先回到对应步骤修正'
      return
    }
    if (pairs.value.length === 0) {
      executeError.value = '没有需要重命名的文件'
      return
    }

    running.value = true
    executeError.value = null
    try {
      report.value = await renameFiles(folderPath.value, { pairs: pairs.value })
    } catch (error) {
      executeError.value = `执行失败：${error instanceof Error ? error.message : String(error)}`
    } finally {
      running.value = false
    }
  }

  function clearReport(): void {
    report.value = null
    executeError.value = null
  }

  /** 撤销本次重命名：把新名字按反向计划改回去。 */
  async function executeRollback(): Promise<void> {
    if (!executable) {
      rollbackError.value = 'Web 端不执行重命名，请复制回退命令到终端运行'
      return
    }
    if (folderPath.value === '') {
      rollbackError.value = '还没有选择作业文件夹'
      return
    }
    if (rollbackPairs.value.length === 0) {
      rollbackError.value = '没有可回退的文件'
      return
    }
    if (report.value === null) {
      rollbackError.value = '请先执行一次重命名，再回退'
      return
    }

    rollbackRunning.value = true
    rollbackError.value = null
    try {
      rollbackReport.value = await renameFiles(folderPath.value, { pairs: rollbackPairs.value })
    } catch (error) {
      rollbackError.value = `回退失败：${error instanceof Error ? error.message : String(error)}`
    } finally {
      rollbackRunning.value = false
    }
  }

  function clearRollbackReport(): void {
    rollbackReport.value = null
    rollbackError.value = null
  }

  return {
    pairs,
    problems,
    duplicateCount,
    executable,
    folderPath,
    commands,
    rollbackPairs,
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
  }
}
