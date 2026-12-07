/**
 * 剪贴板 HTML 表格展平（只在 Web 前端共享层实现，依赖 DOM）。
 *
 * 规范见 spec/roster-normalization.md §9：
 * - 取文档中的第一个 `<table>`，没有则返回空数组；
 * - 单元格按 `th` / `td` 在文档中的顺序读取；
 * - `colspan` 夹到 1–64，`rowspan` 夹到 1–256；
 * - 合并区域按展开后的形状填充（与工作簿规则相反）；
 * - 被上方 `rowspan` 占用的列位跳过；
 * - 取 `textContent` 后按规范清洗。
 *
 * Rust 端不实现这一段（CLI 没有剪贴板场景），但展平之后的规则两端一致。
 */

import { cleanCell } from '@formatname/core-ts/roster'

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
