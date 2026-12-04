/**
 * 花名册导入适配器。
 *
 * GUI 通过浏览器 File API 读文件，CLI 通过 node:fs 读文件；
 * 解析逻辑（delimiter 猜测、表头去重、xlsx 首个工作表）全部复用 lib/roster 与 lib/xlsx。
 */

import { parseDelimitedText, rosterFileKind, rosterSourceOf, tableToRoster } from '../../src/lib/roster'
import { parseXlsxArrayBuffer } from '../../src/lib/xlsx'
import type { RosterData } from '../../src/lib/types'
import { readFileAsArrayBuffer, readTextFile } from './io'

/** 从本地文件导入花名册。hasHeader 决定首行是否当作表头。 */
export async function importRosterFile(filePath: string, hasHeader: boolean): Promise<RosterData> {
  const kind = rosterFileKind(filePath)
  if (kind === 'xlsx') {
    const matrix = await parseXlsxArrayBuffer(readFileAsArrayBuffer(filePath))
    const roster = tableToRoster(matrix, hasHeader, 'xlsx')
    if (!roster) throw new Error('没有解析到表格数据，请检查文件内容')
    return roster
  }
  if (kind === 'text') {
    const text = readTextFile(filePath)
    const roster = tableToRoster(parseDelimitedText(text), hasHeader, rosterSourceOf(filePath))
    if (!roster) throw new Error('没有解析到表格数据，请检查文件内容')
    return roster
  }
  throw new Error('不支持的文件类型：花名册必须是表格（.xlsx / .xls / .csv / .tsv）')
}
