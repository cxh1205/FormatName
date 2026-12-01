import { computed, ref } from 'vue'
import { canExecuteRename, generateCommands, renameFiles } from '../lib/backend'
import { detectOS, osLabel, type OSKind } from '../lib/platform'
import { buildRenamePlan } from '../lib/renamePlan'
import type { RenameReport } from '../lib/types'
import { useWorkflow } from './useWorkflow'

const PLATFORM_OPTIONS: { value: OSKind; label: string }[] = [
  { value: 'windows', label: 'Windows' },
  { value: 'macos', label: 'macOS' },
  { value: 'linux', label: 'Linux' },
]

/**
 * 第 6 步：桌面端执行重命名，网页端生成命令。
 *
 * 两边共用同一份 RenamePlan，避免「网页复制出的命令」和「桌面真执行的改名」
 * 出现两套逻辑。
 */
export function useExecution() {
  const { state } = useWorkflow()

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
  const executable = canExecuteRename()
  const folderPath = computed(() => state.fileSource.folderPath ?? '')

  /** 命令生成的平台，默认按当前系统推断，可手动切换。 */
  const platform = ref<OSKind>(detectOS())
  const platforms = PLATFORM_OPTIONS
  const platformLabel = computed(() => osLabel(platform.value))

  const commands = computed(() => generateCommands({ pairs: pairs.value }, platform.value))

  const copied = ref(false)
  const copyError = ref<string | null>(null)

  async function copyCommands(): Promise<boolean> {
    if (commands.value === '') return false
    try {
      if (typeof navigator !== 'undefined' && navigator.clipboard?.writeText) {
        await navigator.clipboard.writeText(commands.value)
      } else {
        // 非安全上下文（http）下 clipboard API 不可用，退回 textarea + execCommand。
        const helper = document.createElement('textarea')
        helper.value = commands.value
        helper.setAttribute('readonly', '')
        helper.style.position = 'fixed'
        helper.style.opacity = '0'
        document.body.appendChild(helper)
        helper.select()
        const ok = document.execCommand('copy')
        document.body.removeChild(helper)
        if (!ok) throw new Error('浏览器拒绝了复制请求')
      }
      copied.value = true
      copyError.value = null
      window.setTimeout(() => {
        copied.value = false
      }, 2000)
      return true
    } catch (error) {
      copyError.value = `复制失败：${error instanceof Error ? error.message : String(error)}`
      return false
    }
  }

  const running = ref(false)
  const report = ref<RenameReport | null>(null)
  const executeError = ref<string | null>(null)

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

  return {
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
  }
}
