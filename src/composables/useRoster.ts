/**
 * 第 1 步：花名册。
 *
 * 只依赖 `src/engine`：解析能力（xlsx / csv / 矩阵）全部走引擎，
 * 网页端与桌面端的差异由引擎内部消化。
 */

import { computed, ref } from 'vue'

import { engine } from '../engine'
import { parseHtmlTable } from '../engine/shared/htmlTable'
import type { RosterData, RosterSource } from '../engine/contract'
import { t } from '../i18n'
import { useWorkflow } from './useWorkflow'
import { errorText } from './useErrorText'

/** 模块级解析状态：同一时间只有第 1 步在用。 */
const table = ref<string[][]>([])
const hasHeader = ref(true)
const source = ref<RosterSource>('clipboard-text')
const fileName = ref('')
const error = ref<string | null>(null)
const busy = ref(false)

const SOURCE_LABELS: Record<RosterSource, string> = {
  xlsx: 'Excel 文件',
  csv: 'CSV',
  'clipboard-html': 'Excel 粘贴',
  'clipboard-text': '文本粘贴',
}

/**
 * 花名册的三种输入路径。
 *
 * 解析结果先放在本地 `table` 里预览，用户确认表头后才写进工作流状态。
 */
export function useRoster() {
  const { state, applyRoster, next } = useWorkflow()

  /** 本地刚解析的表优先；刷新后没有本地表时回退到工作流里已保存的花名册。 */
  const previewTable = computed<string[][]>(() => {
    if (table.value.length > 0) return table.value
    return state.roster ? [state.roster.headers, ...state.roster.rows] : []
  })

  /** 当前将要采用的花名册。有本地表时按表头开关重算，否则用已保存的那份。 */
  const candidateRoster = computed<RosterData | null>(() => {
    if (table.value.length > 0) {
      // 表头开关会改变「哪一行是表头」，这里按当前开关重算。
      const [first, ...rest] = table.value
      const rows = hasHeader.value ? rest : table.value
      const headers = hasHeader.value ? first : first.map((_, index) => `第 ${index + 1} 列`)
      return {
        headers,
        rows: rows.map((row) => row.slice(0, headers.length)),
        source: source.value,
      }
    }
    return state.roster
  })

  const headers = computed<string[]>(() => candidateRoster.value?.headers ?? [])

  const rowCount = computed(() => candidateRoster.value?.rows.length ?? 0)

  const sourceLabel = computed(() => SOURCE_LABELS[source.value])

  const isLocalTable = computed(() => table.value.length > 0)

  function resetParsed(): void {
    table.value = []
    fileName.value = ''
    error.value = null
    hasHeader.value = true
  }

  /** 上传花名册文件（xlsx / csv / tsv）。 */
  async function loadFile(file: File): Promise<boolean> {
    busy.value = true
    error.value = null
    try {
      const bytes = new Uint8Array(await file.arrayBuffer())
      const roster = await engine.parseRosterFile({
        name: file.name,
        mime: file.type,
        bytes,
      })
      if (!roster) {
        table.value = []
        error.value = t('没有解析到数据，请确认表格里有表头与至少一行数据')
        return false
      }
      table.value = [roster.headers, ...roster.rows]
      source.value = roster.source
      fileName.value = file.name
      hasHeader.value = true
      error.value = null
      return true
    } catch (err) {
      error.value = t('解析失败：{message}', { message: errorText(err) })
      return false
    } finally {
      busy.value = false
    }
  }

  /** 粘贴 CSV 文本。 */
  async function loadCsvText(text: string): Promise<boolean> {
    const trimmed = text.trim()
    if (trimmed === '') {
      error.value = t('请先粘贴 CSV 内容')
      return false
    }
    busy.value = true
    error.value = null
    try {
      const roster = await engine.parseRosterText({
        text: trimmed,
        hasHeader: hasHeader.value,
      })
      if (!roster) {
        table.value = []
        error.value = t('没有解析到表格数据，请检查内容或换一种输入方式')
        return false
      }
      table.value = [roster.headers, ...roster.rows]
      source.value = roster.source
      hasHeader.value = true
      error.value = null
      return true
    } catch (err) {
      error.value = t('解析失败：{message}', { message: errorText(err) })
      return false
    } finally {
      busy.value = false
    }
  }

  /** 粘贴 Excel：优先 text/html 还原列位，拿不到表格时退回纯文本分隔解析。 */
  async function loadClipboard(html: string, text: string): Promise<boolean> {
    const fromHtml = html.trim() !== '' ? parseHtmlTable(html) : []
    if (fromHtml.length > 0) {
      const roster = await engine.parseRosterTable({
        matrix: fromHtml,
        hasHeader: hasHeader.value,
        source: 'clipboard-html',
      })
      if (!roster) {
        error.value = t('没有解析到表格数据，请检查内容或换一种输入方式')
        return false
      }
      table.value = [roster.headers, ...roster.rows]
      source.value = 'clipboard-html'
      hasHeader.value = true
      error.value = null
      return true
    }
    if (text.trim() !== '') {
      return loadCsvText(text)
    }
    error.value = t('剪贴板里没有可解析的表格内容')
    return false
  }

  function toggleHeader(): void {
    hasHeader.value = !hasHeader.value
  }

  /** 确认采用当前解析结果；指纹变化时工作流会清空后续步骤。 */
  async function confirm(): Promise<void> {
    const roster = candidateRoster.value
    if (!roster) {
      error.value = t('花名册没有有效数据行')
      return
    }
    await applyRoster(roster)
    await next()
  }

  return {
    // 状态
    error,
    busy,
    fileName,
    hasHeader,
    sourceLabel,
    isLocalTable,
    headers,
    rowCount,
    previewTable,
    candidateRoster,
    // 操作
    loadFile,
    loadCsvText,
    loadClipboard,
    toggleHeader,
    confirm,
    resetParsed,
  }
}
