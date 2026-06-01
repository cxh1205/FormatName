import type { NamingSegment, FileEntry, TableColumn } from '@/types'

/**
 * 根据命名段和表格数据构建新文件名
 * @param segments 命名段
 * @param allColumns 所有表格列
 * @param rowIndex 匹配到的行索引
 */
export function buildFileName(
  segments: NamingSegment[],
  allColumns: TableColumn[],
  rowIndex: number,
): string {
  return segments
    .map((seg) => {
      if (seg.type === 'connector' || seg.type === 'custom') {
        return seg.value
      }
      // keyword 类型：从对应列取值
      const col = allColumns.find((c) => c.id === seg.value)
      if (col && rowIndex < col.values.length) {
        return col.values[rowIndex] ?? ''
      }
      return ''
    })
    .join('')
}

/**
 * 匹配结果
 */
export interface FileMatch {
  fileIndex: number
  /** 匹配到的行索引，null 表示未匹配 */
  rowIndex: number | null
  /** 用哪个关键词匹配到的 */
  matchedKeyword: string | null
}

/**
 * 将文件列表与表格行进行匹配
 * 按关键词优先级依次尝试，文件原名包含关键词值即认为匹配
 * 每个行只能被匹配一次（先到先得）
 */
export function matchFilesToRows(
  fileEntries: FileEntry[],
  keywordColumns: TableColumn[], // 已按优先级排序
): FileMatch[] {
  const results: FileMatch[] = []
  const usedRows = new Set<number>()

  for (let fi = 0; fi < fileEntries.length; fi++) {
    const entry = fileEntries[fi]!
    const fileName = entry.name.toLowerCase()

    let matchedRow: number | null = null
    let matchedKeyword: string | null = null

    // 按关键词优先级依次尝试匹配
    for (const col of keywordColumns) {
      for (let ri = 0; ri < col.values.length; ri++) {
        if (usedRows.has(ri)) continue
        const val = col.values[ri]?.trim() ?? ''
        if (val.length === 0) continue
        // 文件名包含关键词值即认为匹配
        if (fileName.includes(val.toLowerCase())) {
          matchedRow = ri
          matchedKeyword = col.name
          usedRows.add(ri)
          break
        }
      }
      if (matchedRow !== null) break
    }

    results.push({ fileIndex: fi, rowIndex: matchedRow, matchedKeyword })
  }

  return results
}

/**
 * 为所有文件构建新文件名（先匹配，再构建）
 */
export function buildAllFileNames(
  entries: FileEntry[],
  segments: NamingSegment[],
  allColumns: TableColumn[],
  keywordColumns: TableColumn[],
  tableRows: string[][],
): FileEntry[] {
  // 无表格数据 → 使用原文件名
  if (allColumns.length === 0 || tableRows.length === 0) {
    return entries.map((e) => ({ ...e, newName: e.name, status: 'ready' as const }))
  }

  // 匹配文件到行
  const matches = matchFilesToRows(entries, keywordColumns)

  return entries.map((entry, index) => {
    const match = matches[index]
    if (match === undefined || match.rowIndex === null) {
      // 未匹配到 → 手动处理
      return { ...entry, newName: null, status: 'manual' as const }
    }

    const newName = buildFileName(segments, allColumns, match.rowIndex)
    if (!newName || newName.trim().length === 0) {
      return { ...entry, newName: null, status: 'manual' as const }
    }

    return { ...entry, newName, status: 'ready' as const }
  })
}

/**
 * 检查新文件名之间是否有冲突
 */
export function detectConflicts(entries: FileEntry[]): FileEntry[] {
  const nameCount = new Map<string, number>()
  for (const entry of entries) {
    if (entry.newName) {
      const fullName = entry.newName + entry.extension
      nameCount.set(fullName, (nameCount.get(fullName) ?? 0) + 1)
    }
  }
  return entries.map((entry) => {
    if (entry.newName) {
      const fullName = entry.newName + entry.extension
      const count = nameCount.get(fullName) ?? 0
      if (count > 1) return { ...entry, status: 'conflict' as const }
    }
    return entry
  })
}

/**
 * 生成候选文件名列表
 */
export function generateCandidates(
  entryIndex: number,
  entries: FileEntry[],
  allColumns: TableColumn[],
  rowIndex: number,
): string[] {
  const usedNames = new Set(
    entries
      .filter((_, i) => i !== entryIndex)
      .map((e) => (e.newName ? e.newName + e.extension : ''))
      .filter((n) => n.length > 0),
  )
  const candidates: string[] = []
  const entry = entries[entryIndex]
  if (!entry) return candidates

  const orig = entry.name + entry.extension
  if (!usedNames.has(orig)) candidates.push(orig)

  if (entry.newName) {
    for (let i = 1; i <= 5; i++) {
      const v = `${entry.newName}_${i}${entry.extension}`
      if (!usedNames.has(v)) candidates.push(v)
    }
  }
  return candidates
}

/**
 * 生成默认连接符列表
 */
export function getDefaultConnectors(): NamingSegment[] {
  return [
    { id: 'conn_-', type: 'connector', label: '连字符 -', value: '-' },
    { id: 'conn__', type: 'connector', label: '下划线 _', value: '_' },
    { id: 'conn_space', type: 'connector', label: '空格', value: ' ' },
    { id: 'conn_dot', type: 'connector', label: '点号 .', value: '.' },
    { id: 'conn_plus', type: 'connector', label: '加号 +', value: '+' },
  ]
}
