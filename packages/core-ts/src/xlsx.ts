/**
 * 工作簿（xlsx / xls）读取（规范见 spec/roster-normalization.md §7）。
 *
 * 关键约束：
 * - 读**原始值**，不按显示格式渲染（禁止使用 SheetJS 的 `raw: false` 与 `w` 字段）；
 * - 日期判定只看单元格的有效数字格式，输出按序列值换算，与显示格式无关；
 * - 公式取缓存值，不重算；
 * - 错误值输出错误码文本；
 * - 合并单元格不展开，只有锚点有值；
 * - 默认取第一个**非空**工作表。
 *
 * 通过动态 import 加载 SheetJS，网页端首屏不必为 Excel 解析付出约 300KB 体积。
 */

import { cleanCell, normalizeTable, tableToRoster } from './roster'
import { CoreError } from './errors'
import type { RosterData } from './types'

/** 工作表选择：缺省 = 第一个非空工作表；字符串 = 工作表名；数字 = 1 起始的序号。 */
export type SheetSelector = string | number | null | undefined

/** Excel 错误码 → 文本（spec/roster-normalization.md §2.4）。 */
const ERROR_TEXTS: Record<number, string> = {
  0x00: '#NULL!',
  0x07: '#DIV/0!',
  0x0f: '#VALUE!',
  0x17: '#REF!',
  0x1d: '#NAME?',
  0x24: '#NUM!',
  0x2a: '#N/A',
}

/** 数字格式里的日期标记。m 既可能是月也可能是分钟，判定时一律算作日期标记。 */
const DATE_MARKERS = /[ymdhs]/i

/**
 * 判断有效数字格式是不是日期格式（spec/roster-normalization.md §2.5）。
 * 跳过 "[...]" 区段、双引号文本段与反斜杠转义字符，剩余文本出现 y/m/d/h/s 即为日期格式。
 */
export function isDateFormat(format: string | undefined): boolean {
  if (!format) return false
  if (format === 'General' || format === '@') return false
  let rest = ''
  let index = 0
  while (index < format.length) {
    const char = format[index]
    if (char === '[') {
      const end = format.indexOf(']', index)
      if (end < 0) break
      index = end + 1
      continue
    }
    if (char === '"') {
      const end = format.indexOf('"', index + 1)
      if (end < 0) break
      index = end + 1
      continue
    }
    if (char === '\\') {
      index += 2
      continue
    }
    rest += char
    index += 1
  }
  return DATE_MARKERS.test(rest)
}

/** 把指数记法展开成普通十进制（1e-7 → 0.0000001）。 */
export function expandExponential(value: string): string {
  const match = /^(-?)(\d+)(?:\.(\d+))?[eE]([+-]?\d+)$/.exec(value)
  if (!match) return value
  const [, sign, intPart, fracPart = '', expPart] = match
  const digits = intPart + fracPart
  const pointIndex = intPart.length + Number(expPart)
  if (pointIndex <= 0) return `${sign}0.${'0'.repeat(-pointIndex)}${digits}`
  if (pointIndex >= digits.length) return `${sign}${digits}${'0'.repeat(pointIndex - digits.length)}`
  return `${sign}${digits.slice(0, pointIndex)}.${digits.slice(pointIndex)}`
}

/**
 * 数值 → 字符串（spec/roster-normalization.md §2.2）。
 * 整数输出精确十进制（BigInt），非整数先四舍五入到 15 位有效数字再取最短往返表示。
 */
export function numberToString(value: number): string {
  if (!Number.isFinite(value)) return ''
  if (Number.isInteger(value)) return BigInt(value).toString()
  const rounded = Number(value.toPrecision(15))
  if (Number.isInteger(rounded)) return BigInt(rounded).toString()
  const text = expandExponential(String(rounded))
  if (!text.includes('.')) return text
  return text.replace(/0+$/, '').replace(/\.$/, '')
}

/** Excel 序列值 → 日期或日期时间字符串（spec/roster-normalization.md §2.3）。 */
export function excelSerialToString(serial: number): string {
  if (!Number.isFinite(serial)) return ''
  const total = Math.round(serial * 86400)
  const days = Math.floor(total / 86400)
  const rest = total - days * 86400

  let year = 1899
  let month = 12
  let day = 31
  if (days === 60) {
    // Excel 虚构日：1900 年并不是闰年
    year = 1900
    month = 2
    day = 29
  } else {
    const base = Date.UTC(1899, 11, 31)
    const offset = days <= 59 ? days : days - 1
    const date = new Date(base + offset * 86400000)
    year = date.getUTCFullYear()
    month = date.getUTCMonth() + 1
    day = date.getUTCDate()
  }

  const dateText = `${String(year).padStart(4, '0')}-${String(month).padStart(2, '0')}-${String(day).padStart(2, '0')}`
  if (rest === 0) return dateText
  const hours = Math.floor(rest / 3600)
  const minutes = Math.floor((rest % 3600) / 60)
  const seconds = rest % 60
  return `${dateText} ${String(hours).padStart(2, '0')}:${String(minutes).padStart(2, '0')}:${String(seconds).padStart(2, '0')}`
}

/** 读取器直接给出的 ISO 日期字符串 → 规范化的 YYYY-MM-DD[ HH:MM:SS]。 */
export function isoDateToString(value: unknown): string {
  if (value instanceof Date) {
    const iso = value.toISOString()
    return isoDateToString(iso)
  }
  const text = String(value ?? '')
  const match = /^(\d{4}-\d{2}-\d{2})(?:[T ](\d{2}:\d{2})(?::(\d{2}))?)?/.exec(text)
  if (!match) return cleanCell(text)
  const [, date, time, seconds] = match
  if (!time) return date
  return `${date} ${time}:${seconds ?? '00'}`
}

/** 单元格 → 字符串（spec/roster-normalization.md §2、§7.2）。 */
function cellToString(cell: {
  t?: string
  v?: unknown
  z?: string
  f?: unknown
}): string {
  const value = cell.v
  if (value === undefined || value === null) return ''
  switch (cell.t) {
    case 'e':
      return ERROR_TEXTS[Number(value)] ?? '#ERROR'
    case 'b':
      return value ? 'TRUE' : 'FALSE'
    case 'd':
      return isoDateToString(value)
    case 's':
    case 'str':
      return cleanCell(value)
    case 'n': {
      const numeric = Number(value)
      if (!Number.isFinite(numeric)) return ''
      if (isDateFormat(cell.z)) return excelSerialToString(numeric)
      return numberToString(numeric)
    }
    case 'z':
      return ''
    default:
      return cleanCell(value)
  }
}

/** 工作簿原始结构的最小描述（避免把 SheetJS 的类型泄漏到公共 API）。 */
interface RawSheet {
  name: string
  cells: Map<string, { t?: string; v?: unknown; z?: string; f?: unknown }>
  rowCount: number
  columnCount: number
}

/** 读取工作簿并转成「行 × 列」的原始单元格表。 */
async function readRawSheets(buffer: ArrayBuffer): Promise<RawSheet[]> {
  const XLSX = await import('xlsx')
  const workbook = XLSX.read(new Uint8Array(buffer), {
    type: 'array',
    cellNF: true,
    cellDates: false,
  })
  const sheets: RawSheet[] = []
  for (const name of workbook.SheetNames) {
    const sheet = workbook.Sheets[name]
    if (!sheet) {
      sheets.push({ name, cells: new Map(), rowCount: 0, columnCount: 0 })
      continue
    }
    const cells = new Map<string, { t?: string; v?: unknown; z?: string; f?: unknown }>()
    const ref = sheet['!ref'] as string | undefined
    let rowCount = 0
    let columnCount = 0
    if (ref) {
      const range = XLSX.utils.decode_range(ref)
      rowCount = range.e.r - range.s.r + 1
      columnCount = range.e.c - range.s.c + 1
      for (let row = range.s.r; row <= range.e.r; row += 1) {
        for (let column = range.s.c; column <= range.e.c; column += 1) {
          const address = XLSX.utils.encode_cell({ r: row, c: column })
          const cell = sheet[address] as
            | { t?: string; v?: unknown; z?: string; f?: unknown }
            | undefined
          if (!cell) continue
          cells.set(address, cell)
        }
      }
    }
    sheets.push({ name, cells, rowCount, columnCount })
  }
  return sheets
}

/** 把原始工作表转成二维字符串表。 */
function rawSheetToMatrix(sheet: RawSheet): string[][] {
  if (sheet.rowCount === 0 || sheet.columnCount === 0) return []
  const rows: string[][] = []
  for (let row = 0; row < sheet.rowCount; row += 1) {
    const line: string[] = []
    for (let column = 0; column < sheet.columnCount; column += 1) {
      const address = columnName(column) + String(row + 1)
      const cell = sheet.cells.get(address)
      line.push(cell ? cellToString(cell) : '')
    }
    rows.push(line)
  }
  return rows
}

/** 列序号 → 列名（0 → A，26 → AA）。 */
function columnName(index: number): string {
  let name = ''
  let rest = index
  while (rest >= 0) {
    name = String.fromCharCode(65 + (rest % 26)) + name
    rest = Math.floor(rest / 26) - 1
  }
  return name
}

/** 按名字或序号选出工作表；找不到抛 INVALID_INPUT。 */
function selectSheet(sheets: RawSheet[], selector: SheetSelector): RawSheet {
  if (selector === undefined || selector === null) {
    for (const sheet of sheets) {
      if (rawSheetToMatrix(sheet).some((row) => row.some((cell) => cell !== ''))) return sheet
    }
    return sheets[0] ?? { name: '', cells: new Map(), rowCount: 0, columnCount: 0 }
  }
  if (typeof selector === 'number') {
    const sheet = sheets[selector - 1]
    if (!sheet) throw new CoreError('INVALID_INPUT')
    return sheet
  }
  const sheet = sheets.find((item) => item.name === selector)
  if (!sheet) throw new CoreError('INVALID_INPUT')
  return sheet
}

/**
 * 读取工作簿并返回规整后的二维表（未做表头处理）。
 * 兼容旧调用方：`parseXlsxArrayBuffer` 只取第一个非空工作表。
 */
export async function parseXlsxArrayBuffer(buffer: ArrayBuffer): Promise<string[][]> {
  const sheets = await readRawSheets(buffer)
  const sheet = selectSheet(sheets, null)
  return normalizeTable(rawSheetToMatrix(sheet))
}

/** 读取工作簿并返回花名册。 */
export async function rosterFromWorkbook(
  buffer: ArrayBuffer,
  options: { hasHeader: boolean; sheet?: SheetSelector },
): Promise<RosterData | null> {
  const sheets = await readRawSheets(buffer)
  const sheet = selectSheet(sheets, options.sheet ?? null)
  return tableToRoster(rawSheetToMatrix(sheet), options.hasHeader, 'xlsx')
}
