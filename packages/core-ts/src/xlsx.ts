/**
 * xlsx 解析单独放一个模块，并通过动态 import 加载 SheetJS。
 * 这样网页端打开首屏时不需要为 Excel 解析付出约 300KB 的体积。
 */

import { normalizeTable } from './roster'

/** 用 SheetJS 读取工作簿字节，取第一个工作表并转成二维表。 */
export async function parseXlsxArrayBuffer(buffer: ArrayBuffer): Promise<string[][]> {
  const { read, utils } = await import('xlsx')
  const workbook = read(new Uint8Array(buffer), { type: 'array' })
  const sheetName = workbook.SheetNames[0]
  if (!sheetName) return []
  const sheet = workbook.Sheets[sheetName]
  if (!sheet) return []
  const matrix = utils.sheet_to_json<unknown[]>(sheet, { header: 1, raw: false, defval: '' })
  return normalizeTable(
    matrix.map((row) => (Array.isArray(row) ? row.map((cell) => String(cell ?? '')) : [])),
  )
}
