/**
 * 第 6 步：桌面端执行重命名，网页端生成命令。
 *
 * 计划与命令全部由**引擎**算（桌面端走 Rust，网页端走 TypeScript），
 * 两边共用同一份逻辑，不会出现「网页复制出的命令」和「桌面真执行的改名」两套规则。
 */

import { computed, ref, watch } from 'vue'

import { engine } from '../engine'
import type { EngineRenamePlan, EngineRenameReport } from '../engine/contract'
import { t } from '../i18n'
import { useShell } from './useShell'
import { useWorkflow } from './useWorkflow'
import { errorText } from './useErrorText'

export function useExecution() {
  const { state } = useWorkflow()
  const { active: shell } = useShell()

  const executable = engine.capabilities.executeRename
  const folderPath = computed(() => state.fileSource.folderPath ?? '')

  /** 重命名计划（引擎算）。 */
  const planResult = ref<EngineRenamePlan>({
    pairs: [],
    problems: [],
    duplicateCount: 0,
    targets: [],
  })

  const pairs = computed(() => planResult.value.pairs)
  const problems = computed(() => planResult.value.problems)
  /** 因重名被自动编号的文件数。 */
  const duplicateCount = computed(() => planResult.value.duplicateCount)

  /** 终端命令（引擎算）。 */
  const commands = ref('')

  /** 反向计划：把新名字改回原名。 */
  const rollbackPairs = computed(() =>
    pairs.value.map((pair) => ({ from: pair.to, to: pair.from })),
  )

  /** Web 端可复制的回退命令。 */
  const rollbackCommands = ref('')

  const running = ref(false)
  const report = ref<EngineRenameReport | null>(null)
  const executeError = ref<string | null>(null)

  const rollbackRunning = ref(false)
  const rollbackReport = ref<EngineRenameReport | null>(null)
  const rollbackError = ref<string | null>(null)

  /** 重新计算计划与命令。 */
  async function refresh(): Promise<void> {
    planResult.value = await engine.buildRenamePlan({
      entries: state.fileSource.entries,
      mappings: state.mappings,
      roster: state.roster,
      segments: state.formatSegments,
    })
    commands.value = await engine.generateRenameCommands(pairs.value, shell.value)
    rollbackCommands.value = await engine.generateRenameCommands(
      rollbackPairs.value,
      shell.value,
    )
  }

  // 映射、格式或文件清单变化时重算计划；shell 变化时只重算命令。
  watch(
    () => [state.mappings, state.formatSegments, state.fileSource.entries, state.roster],
    () => void refresh(),
    { deep: true, immediate: true },
  )
  watch(
    () => shell.value,
    () => void refresh(),
  )

  async function execute(): Promise<void> {
    if (!executable) {
      executeError.value = t('Web 端不执行重命名，请复制命令到终端运行')
      return
    }
    if (folderPath.value === '') {
      executeError.value = t('还没有选择作业文件夹，请回到第 4 步')
      return
    }
    if (problems.value.length > 0) {
      executeError.value = t('还有未解决的问题，先回到对应步骤修正')
      return
    }
    if (pairs.value.length === 0) {
      executeError.value = t('没有需要重命名的文件')
      return
    }

    running.value = true
    executeError.value = null
    try {
      report.value = await engine.renameFiles(folderPath.value, planResult.value)
    } catch (error) {
      executeError.value = t('执行失败：{message}', { message: errorText(error) })
    } finally {
      running.value = false
    }
  }

  function clearReport(): void {
    report.value = null
    executeError.value = null
  }

  /** 撤销本次重命名：按 manifest 把文件改回原名。 */
  async function executeRollback(): Promise<void> {
    if (!executable) {
      rollbackError.value = t('Web 端不执行重命名，请复制回退命令到终端运行')
      return
    }
    if (folderPath.value === '') {
      rollbackError.value = t('还没有选择作业文件夹')
      return
    }
    if (rollbackPairs.value.length === 0) {
      rollbackError.value = t('没有可回退的文件')
      return
    }
    if (report.value === null) {
      rollbackError.value = t('请先执行一次重命名，再回退')
      return
    }

    rollbackRunning.value = true
    rollbackError.value = null
    try {
      rollbackReport.value = await engine.undoRename(
        folderPath.value,
        report.value.manifestPath,
      )
    } catch (error) {
      rollbackError.value = t('回退失败：{message}', { message: errorText(error) })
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
    refresh,
    execute,
    clearReport,
    rollbackRunning,
    rollbackReport,
    rollbackError,
    executeRollback,
    clearRollbackReport,
  }
}
