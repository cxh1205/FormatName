import { computed, ref } from 'vue'
import {
  normalizeTable,
  parseDelimitedText,
  rosterFileKind,
  rosterSourceOf,
  rosterToTable,
  tableToRoster,
} from '../lib/roster'
import { parseHtmlTable } from '../engine/shared/htmlTable'
import type { RosterData, RosterSource } from '../lib/types'
import { useWorkflow } from './useWorkflow'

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
 * 解析结果先放在本地 table 里预览，用户确认表头后才写进工作流状态。
 */
export function useRoster() {
  const { state, applyRoster, next } = useWorkflow()

  /** 本地刚解析的表优先；刷新后没有本地表时回退到工作流里已保存的花名册。 */
  const previewTable = computed<string[][]>(() => {
    if (table.value.length > 0) return table.value
    return state.roster ? rosterToTable(state.roster) : []
  })

  /** 当前将要采用的花名册。有本地表时按表头开关重算，否则用已保存的那份。 */
  const candidateRoster = computed<RosterData | null>(() => {
    if (table.value.length > 0) return tableToRoster(table.value, hasHeader.value, source.value)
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

  /** 统一入口：规整矩阵，记录来源，清空上一次的错误。 */
  function applyMatrix(matrix: string[][], from: RosterSource, name = ''): void {
    const normalized = normalizeTable(matrix)
    if (normalized.length === 0) {
      table.value = []
      error.value = '没有解析到表格数据，请检查内容或换一种输入方式'
      return
    }
    table.value = normalized
    source.value = from
    fileName.value = name
    hasHeader.value = true
    error.value = null
  }

  async function loadFile(file: File): Promise<boolean> {
    busy.value = true
    error.value = null
    const kind = rosterFileKind(file.name, file.type)
    try {
      if (kind === 'xlsx') {
        const { parseXlsxArrayBuffer } = await import('../lib/xlsx')
        const matrix = await parseXlsxArrayBuffer(await file.arrayBuffer())
        applyMatrix(matrix, 'xlsx', file.name)
        return true
      }
      if (kind === 'text') {
        applyMatrix(parseDelimitedText(await file.text()), rosterSourceOf(file.name), file.name)
        return true
      }
      error.value = '不支持的文件类型：花名册必须是表格（.xlsx / .xls / .csv）'
      return false
    } catch (err) {
      error.value = `解析失败：${err instanceof Error ? err.message : String(err)}`
      return false
    } finally {
      busy.value = false
    }
  }

  function loadCsvText(text: string): boolean {
    const trimmed = text.trim()
    if (trimmed === '') {
      error.value = '请先粘贴 CSV 内容'
      return false
    }
    applyMatrix(parseDelimitedText(trimmed), 'csv')
    return table.value.length > 0
  }

  /** 粘贴 Excel：优先 text/html 还原列位，拿不到表格时退回纯文本分隔解析。 */
  function loadClipboard(html: string, text: string): boolean {
    const fromHtml = html.trim() !== '' ? parseHtmlTable(html) : []
    if (fromHtml.length > 0) {
      applyMatrix(fromHtml, 'clipboard-html')
      return table.value.length > 0
    }
    if (text.trim() !== '') {
      applyMatrix(parseDelimitedText(text), 'clipboard-text')
      return table.value.length > 0
    }
    error.value = '剪贴板里没有可解析的表格内容'
    return false
  }

  function toggleHeader(): void {
    hasHeader.value = !hasHeader.value
  }

  /** 确认采用当前解析结果；指纹变化时工作流会清空后续步骤。 */
  function confirm(): void {
    const roster = candidateRoster.value
    if (!roster) {
      error.value = '花名册没有有效数据行'
      return
    }
    applyRoster(roster)
    next()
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
