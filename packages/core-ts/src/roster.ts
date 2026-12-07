/**
 * 花名册解析的纯逻辑（规范见 spec/roster-normalization.md）。
 *
 * 三条输入路径最终都归一成一张二维字符串表，再交给 tableToRoster：
 * - 分隔文本：csv / tsv / 粘贴纯文本；
 * - 工作簿：xlsx / xls（见 ./xlsx.ts）；
 * - 矩阵：剪贴板 HTML 展平后的结果或外部直接传入。
 *
 * 跨语言约束：本文件的空白集、清洗顺序、日期与数值换算都必须与 crates/core 逐字一致，
 * 详情以 spec/roster-normalization.md 为准。
 */

import Papa from 'papaparse'
import { WHITESPACE_CHARS, trimWhitespace } from './text'
import type { RosterData, RosterSource } from './types'

/** 可参与猜测的分隔符。制表符优先，避免 CSV 里的逗号误判。 */
const DELIMITER_CANDIDATES = ['\t', ',', ';', '|'] as const

/** 零宽字符会污染取值，先清掉。 */
const ZERO_WIDTH_PATTERN = /[\u200B\u200C\u200D\uFEFF]/g

/** 首尾空白（显式空白集，两端一致）。 */
const WHITESPACE_PATTERN = new RegExp(
  `^[${WHITESPACE_CHARS}]+|[${WHITESPACE_CHARS}]+$`,
  'g',
)

export { trimWhitespace }

/**
 * 单元格清洗：删除零宽字符 → 不换行空格转普通空格 → CRLF/CR 转 LF → 去首尾空白。
 * 顺序固定，与 spec/roster-normalization.md §3 一致。
 */
export function cleanCell(value: unknown): string {
  return String(value ?? '')
    .replace(ZERO_WIDTH_PATTERN, '')
    .replace(/\u00A0/g, ' ')
    .replace(/\r\n?/g, '\n')
    .replace(WHITESPACE_PATTERN, '')
}

/** 猜测分隔符：看首个非空行里哪个候选出现次数最多（并列取候选顺序靠前的）。 */
export function detectDelimiter(text: string): string {
  const firstLine = text.split(/\r?\n/).find((line) => trimWhitespace(line) !== '') ?? ''
  let best: string = DELIMITER_CANDIDATES[0]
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
    .map((line) => trimWhitespace(line))
    .filter((line) => line !== '')
}

/**
 * 解析分隔文本（CSV / TSV / 分号分隔）。支持引号包裹与字段内换行。
 */
export function parseDelimitedText(text: string, delimiter = detectDelimiter(text)): string[][] {
  const withoutBom = text.charCodeAt(0) === 0xfeff ? text.slice(1) : text
  const parsed = Papa.parse<string[]>(withoutBom, {
    delimiter,
    skipEmptyLines: 'greedy',
    newline: undefined,
  })
  return (parsed.data as unknown as unknown[][]).map((row) => row.map(cleanCell))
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
    const base = trimWhitespace(header) === '' ? `第 ${index + 1} 列` : trimWhitespace(header)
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

/** 分隔文本 → RosterData（一步到位）。 */
export function rosterFromText(
  text: string,
  options: { delimiter?: string | null; hasHeader: boolean; source?: RosterSource },
): RosterData | null {
  const delimiter = options.delimiter ?? detectDelimiter(text)
  return tableToRoster(parseDelimitedText(text, delimiter), options.hasHeader, options.source ?? 'clipboard-text')
}

/** 二维表 → RosterData（与 tableToRoster 等价，语义更直白）。 */
export function rosterFromMatrix(
  matrix: string[][],
  hasHeader: boolean,
  source: RosterSource,
): RosterData | null {
  return tableToRoster(matrix, hasHeader, source)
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
