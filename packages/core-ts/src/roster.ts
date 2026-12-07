/**
 * 花名册解析的纯逻辑。
 *
 * 三条输入路径最终都归一成一张二维字符串表，再交给 tableToRoster：
 * - 文件：csv / txt 直接读文本，xlsx 用 SheetJS 读第一个工作表；
 * - 粘贴 CSV：按分隔符拆行；
 * - 粘贴 Excel：优先读 text/html，用 DOMParser 还原行列（合并单元格会被展开填充）。
 */

import Papa from 'papaparse'
import type { RosterData, RosterSource } from './types'

/** 可参与猜测的分隔符。制表符优先，避免 CSV 里的逗号误判。 */
const DELIMITER_CANDIDATES = ['\t', ',', ';', '|']

/** 零宽字符与不换行空格会污染取值，先清掉。 */
function cleanCell(value: unknown): string {
  return String(value ?? '')
    .replace(/[\u200b\u200c\u200d\ufeff]/g, '')
    .replace(/\u00a0/g, ' ')
    .replace(/\r\n?/g, '\n')
    .trim()
}

/** 猜测分隔符：看首个非空行里哪个候选出现次数最多。 */
export function detectDelimiter(text: string): string {
  const firstLine = text.split(/\r?\n/).find((line) => line.trim() !== '') ?? ''
  let best = '\t'
  let bestCount = 0
  for (const candidate of DELIMITER_CANDIDATES) {
    const count = firstLine.split(candidate).length - 1
    if (count > bestCount) {
      best = candidate
      bestCount = count
    }
  }
  return best
}

/** 按行拆分粘贴的纯文本；空行丢弃。 */
export function splitNonEmptyLines(text: string): string[] {
  return text
    .split(/\r?\n/)
    .map((line) => line.trim())
    .filter((line) => line !== '')
}

/**
 * 解析分隔文本（CSV / TSV / 分号分隔）。支持引号包裹与字段内换行。
 */
export function parseDelimitedText(text: string, delimiter = detectDelimiter(text)): string[][] {
  const parsed = Papa.parse<string[]>(text, {
    delimiter,
    skipEmptyLines: 'greedy',
    newline: undefined,
  })
  return (parsed.data as unknown as unknown[][]).map((row) => row.map(cleanCell))
}

/** 从 Excel 复制出来的 HTML 表格还原为二维表，合并单元格按展开后填充。 */
export function parseHtmlTable(html: string): string[][] {
  if (typeof DOMParser === 'undefined') return []
  const doc = new DOMParser().parseFromString(html, 'text/html')
  const table = doc.querySelector('table')
  if (!table) return []

  const matrix: string[][] = []
  const ensureRow = (index: number): string[] => {
    while (matrix.length <= index) matrix.push([])
    return matrix[index]
  }

  const rows = Array.from(table.querySelectorAll('tr'))
  rows.forEach((row, rowIndex) => {
    const cells = Array.from(row.querySelectorAll('th, td'))
    let column = 0
    for (const cell of cells) {
      const target = ensureRow(rowIndex)
      // 跳过被上方 rowspan 占用的位置
      while (target[column] !== undefined) column += 1
      const text = cleanCell(cell.textContent)
      const colspan = Math.max(1, Math.min(Number(cell.getAttribute('colspan') ?? 1) || 1, 64))
      const rowspan = Math.max(1, Math.min(Number(cell.getAttribute('rowspan') ?? 1) || 1, 256))
      for (let dr = 0; dr < rowspan; dr += 1) {
        const targetRow = ensureRow(rowIndex + dr)
        for (let dc = 0; dc < colspan; dc += 1) {
          targetRow[column + dc] = text
        }
      }
      column += colspan
    }
  })

  return matrix
}

/**
 * 规整二维表：去全空行、补齐行宽到最大列数、去掉全空的尾部列。
 * 这一步之后，任何一行的长度都等于列数，后续按列取值不会越界。
 */
export function normalizeTable(matrix: string[][]): string[][] {
  const rows = matrix
    .map((row) => row.map(cleanCell))
    .filter((row) => row.some((cell) => cell !== ''))
  if (rows.length === 0) return []

  const width = Math.max(...rows.map((row) => row.length))
  const padded = rows.map((row) =>
    Array.from({ length: width }, (_, index) => row[index] ?? ''),
  )

  // 去掉尾部整列为空的列
  let lastUsed = width - 1
  while (lastUsed >= 0 && padded.every((row) => row[lastUsed] === '')) lastUsed -= 1
  if (lastUsed < 0) return []

  const columns = lastUsed + 1
  return padded.map((row) => row.slice(0, columns))
}

/** 表头去重：重名列追加序号，避免后续按列名取值时撞车。 */
export function dedupeHeaders(headers: string[]): string[] {
  const seen = new Map<string, number>()
  return headers.map((header, index) => {
    const base = header.trim() === '' ? `第 ${index + 1} 列` : header.trim()
    const count = seen.get(base) ?? 0
    seen.set(base, count + 1)
    return count === 0 ? base : `${base} (${count + 1})`
  })
}

/**
 * 二维表 → RosterData。
 * hasHeader 为 false 时自动生成「第 N 列」表头，并把首行当作数据。
 */
export function tableToRoster(
  matrix: string[][],
  hasHeader: boolean,
  source: RosterSource,
): RosterData | null {
  const table = normalizeTable(matrix)
  if (table.length === 0) return null

  const width = table[0].length
  const headerRow = hasHeader ? table[0] : Array.from({ length: width }, (_, index) => `第 ${index + 1} 列`)
  const dataRows = hasHeader ? table.slice(1) : table
  if (dataRows.length === 0) return null

  return {
    headers: dedupeHeaders(headerRow),
    rows: dataRows,
    source,
  }
}

/** 花名册文件的解析方式。注意：这是「输入格式分派」，与内容识别的扩展名硬编码无关。 */
export type RosterFileKind = 'xlsx' | 'text'

const XLSX_EXTENSIONS = ['.xlsx', '.xls', '.xlsm'] as const
/** 只接受表格类纯文本：.txt 无法保证列结构，不再作为花名册来源。 */
const TEXT_EXTENSIONS = ['.csv', '.tsv'] as const

/**
 * 判断花名册文件走哪种解析器。
 * 先看扩展名，拿不到时看 MIME（浏览器拖拽有时不给扩展名）。
 * 注意：.txt 不是表格，这里明确不支持。
 */
export function rosterFileKind(fileName: string, mimeType = ''): RosterFileKind | null {
  const name = fileName.toLowerCase()
  if (XLSX_EXTENSIONS.some((extension) => name.endsWith(extension))) return 'xlsx'
  if (TEXT_EXTENSIONS.some((extension) => name.endsWith(extension))) return 'text'

  const mime = mimeType.toLowerCase()
  if (mime.includes('spreadsheet') || mime.includes('excel') || mime.includes('sheet')) return 'xlsx'
  if (mime === 'text/csv' || mime === 'text/tab-separated-values') return 'text'
  return null
}

/** 文本类花名册的来源标记：.csv 记为 csv，其余按纯文本粘贴处理。 */
export function rosterSourceOf(fileName: string): RosterSource {
  return fileName.toLowerCase().endsWith('.csv') ? 'csv' : 'clipboard-text'
}

/** 把已解析的花名册还原成二维表，用于预览与重新编排表头。 */
export function rosterToTable(roster: RosterData): string[][] {
  return [roster.headers, ...roster.rows]
}
