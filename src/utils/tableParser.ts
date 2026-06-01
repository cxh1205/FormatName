import type { TableData, TableColumn } from '@/types'

/**
 * 从二维数组构建 TableData 对象
 * 第一行为表头，后续行为数据行
 */
export function arrayToTableData(data: string[][]): TableData {
  if (data.length === 0) {
    return { columns: [], rows: [], rowCount: 0 }
  }

  // 规范化：找到最长行的长度
  const maxCols = Math.max(...data.map((row) => row.length))

  // 如果第一行作为表头，需要处理表头为空的情况
  const headerRow = data[0] ?? []
  const normalizedHeaders = Array.from({ length: maxCols }, (_, i) => headerRow[i] ?? `列 ${i + 1}`)

  const columns: TableColumn[] = normalizedHeaders.map((name, index) => ({
    id: `col_${index}`,
    name,
    values: [],
    selected: false,
    recommendation: 'neutral' as const,
    reason: null,
  }))

  // 填充数据
  const dataRows = data.slice(1)
  const rows: string[][] = []

  for (const row of dataRows) {
    const normalizedRow = Array.from({ length: maxCols }, (_, i) => row[i] ?? '')
    rows.push(normalizedRow)
    for (let i = 0; i < maxCols; i++) {
      columns[i]!.values.push(normalizedRow[i] ?? '')
    }
  }

  return { columns, rows, rowCount: rows.length }
}

/**
 * 解析 CSV 文本为二维数组
 */
export function parseCSV(text: string): string[][] {
  const trimmed = text.trim()
  if (trimmed.length === 0) return []

  const rows: string[][] = []
  const lines = trimmed.split('\n')

  for (const line of lines) {
    const cells: string[] = []
    let current = ''
    let inQuotes = false

    for (let i = 0; i < line.length; i++) {
      const ch = line[i]!
      if (ch === '"') {
        if (inQuotes && line[i + 1] === '"') {
          current += '"'
          i++ // 跳过转义的引号
        } else {
          inQuotes = !inQuotes
        }
      } else if ((ch === ',' || ch === '\t') && !inQuotes) {
        cells.push(current.trim())
        current = ''
      } else {
        current += ch
      }
    }
    cells.push(current.trim())
    rows.push(cells)
  }

  return rows
}

/**
 * 解析 JSON 为二维数组
 * 支持对象数组和二维数组两种格式
 */
export function parseJSON(text: string): string[][] {
  const parsed = JSON.parse(text)

  if (Array.isArray(parsed)) {
    if (parsed.length === 0) return []

    // 对象数组格式：[{a:1, b:2}, ...]
    if (typeof parsed[0] === 'object' && parsed[0] !== null && !Array.isArray(parsed[0])) {
      const headers = Object.keys(parsed[0] as Record<string, unknown>)
      const rows = parsed.map((obj: Record<string, unknown>) => headers.map((h) => String(obj[h] ?? '')))
      return [headers, ...rows]
    }

    // 二维数组格式：[["a","b"], ["1","2"]]
    if (Array.isArray(parsed[0])) {
      return parsed as string[][]
    }
  }

  throw new Error('不支持的 JSON 格式：需要对象数组或二维数组')
}

/**
 * 解析 Markdown 表格文本为 TableData
 */
export function parseMarkdownTable(text: string): TableData {
  const lines = text
    .trim()
    .split('\n')
    .map((l) => l.trim())
    .filter((l) => l.length > 0)

  if (lines.length < 2) {
    throw new Error('Markdown 表格至少需要表头和分隔行')
  }

  // 第一行是表头
  const headerLine = lines[0]!
  // 第二行是分隔符 |---|---|
  const separatorLine = lines[1]!
  // 剩余为数据行
  const dataLines = lines.slice(2)

  if (!separatorLine.includes('---')) {
    throw new Error('未检测到有效的 Markdown 表格分隔行')
  }

  const parseRow = (line: string): string[] => {
    return line
      .split('|')
      .map((c) => c.trim())
      .filter((c) => c.length > 0)
  }

  const headers = parseRow(headerLine)
  const rows = dataLines.map(parseRow)

  const allRows = [headers, ...rows]
  return arrayToTableData(allRows)
}

/**
 * 从粘贴文本自动检测格式并解析
 */
export function parsePastedText(text: string): string[][] {
  const trimmed = text.trim()

  // 尝试 JSON
  if (trimmed.startsWith('[') || trimmed.startsWith('{')) {
    try {
      return parseJSON(trimmed)
    } catch {
      // 继续尝试其他格式
    }
  }

  // 尝试 Markdown 表格
  if (trimmed.includes('|') && trimmed.includes('---')) {
    try {
      const tableData = parseMarkdownTable(trimmed)
      const allRows = [tableData.columns.map((c) => c.name), ...tableData.rows]
      return allRows
    } catch {
      // 继续尝试
    }
  }

  // 尝试 CSV（包含逗号或制表符）
  if (trimmed.includes(',') || trimmed.includes('\t')) {
    return parseCSV(trimmed)
  }

  // 尝试按制表符分割（粘贴的表格通常用 Tab 分隔）
  if (trimmed.includes('\t')) {
    return trimmed.split('\n').map((line) => line.split('\t'))
  }

  throw new Error('无法识别粘贴内容的格式，请尝试使用 CSV、JSON 或 Markdown 表格格式')
}
