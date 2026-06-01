/**
 * 文件名构建工具测试
 */
import { describe, it, expect } from 'vitest'
import {
  buildFileName,
  buildAllFileNames,
  detectConflicts,
  generateCandidates,
  getDefaultConnectors,
} from '@/utils/nameBuilder'
import type { NamingSegment, FileEntry, TableColumn } from '@/types'

const makeCol = (id: string, name: string, values: string[]): TableColumn => ({
  id, name, values, selected: true, recommendation: 'recommended', reason: null,
})

/* ==================== buildFileName ==================== */
describe('buildFileName', () => {
  it('用关键词构建文件名', () => {
    const segments: NamingSegment[] = [
      { id: '1', type: 'keyword', label: '姓名', value: 'col_name' },
    ]
    const cols = [makeCol('col_name', '姓名', ['张三'])]
    expect(buildFileName(segments, cols, 0)).toBe('张三')
  })

  it('关键词 + 连接符', () => {
    const segments: NamingSegment[] = [
      { id: '1', type: 'keyword', label: '姓名', value: 'col_name' },
      { id: '2', type: 'connector', label: '-', value: '-' },
      { id: '3', type: 'keyword', label: '部门', value: 'col_dept' },
    ]
    const cols = [
      makeCol('col_name', '姓名', ['张三']),
      makeCol('col_dept', '部门', ['技术部']),
    ]
    expect(buildFileName(segments, cols, 0)).toBe('张三-技术部')
  })

  it('自定义文本', () => {
    const segments: NamingSegment[] = [
      { id: '1', type: 'custom', label: 'file_', value: 'file_' },
      { id: '2', type: 'keyword', label: '姓名', value: 'col_name' },
    ]
    const cols = [makeCol('col_name', '姓名', ['张三'])]
    expect(buildFileName(segments, cols, 0)).toBe('file_张三')
  })

  it('多连接符', () => {
    const segments: NamingSegment[] = [
      { id: '1', type: 'keyword', label: 'A', value: 'c1' },
      { id: '2', type: 'connector', label: '_', value: '_' },
      { id: '3', type: 'keyword', label: 'B', value: 'c2' },
      { id: '4', type: 'connector', label: '-', value: '-' },
      { id: '5', type: 'keyword', label: 'C', value: 'c3' },
    ]
    const cols = [
      makeCol('c1', 'A', ['a']),
      makeCol('c2', 'B', ['b']),
      makeCol('c3', 'C', ['c']),
    ]
    expect(buildFileName(segments, cols, 0)).toBe('a_b-c')
  })

  it('空格连接符', () => {
    const segments: NamingSegment[] = [
      { id: '1', type: 'keyword', label: '名', value: 'c1' },
      { id: '2', type: 'connector', label: ' ', value: ' ' },
      { id: '3', type: 'keyword', label: '姓', value: 'c2' },
    ]
    const cols = [
      makeCol('c1', '名', ['三']),
      makeCol('c2', '姓', ['张']),
    ]
    expect(buildFileName(segments, cols, 0)).toBe('三 张')
  })
})

/* ==================== buildAllFileNames ==================== */
describe('buildAllFileNames', () => {
  it('为所有文件构建新文件名（通过关键词匹配）', () => {
    // 文件名包含关键词值 → 匹配到对应行
    const entries: FileEntry[] = [
      { originalName: '张三_report.txt', name: '张三_report', extension: '.txt', newName: null, status: 'ready' },
      { originalName: '李四_note.txt', name: '李四_note', extension: '.txt', newName: null, status: 'ready' },
    ]
    const segments: NamingSegment[] = [
      { id: '1', type: 'keyword', label: '姓名', value: 'col_name' },
    ]
    const cols = [makeCol('col_name', '姓名', ['张三', '李四'])]
    const result = buildAllFileNames(entries, segments, cols, cols, [['张三'], ['李四']])
    expect(result[0]!.newName).toBe('张三')
    expect(result[1]!.newName).toBe('李四')
  })

  it('无关键词时使用原名', () => {
    const entries: FileEntry[] = [
      { originalName: 'test.txt', name: 'test', extension: '.txt', newName: null, status: 'ready' },
    ]
    const result = buildAllFileNames(entries, [], [], [], [])
    expect(result[0]!.newName).toBe('test')
  })

  it('构建结果为空时标记为 manual', () => {
    const entries: FileEntry[] = [
      { originalName: '1.txt', name: '1', extension: '.txt', newName: null, status: 'ready' },
    ]
    const segments: NamingSegment[] = [
      { id: '1', type: 'keyword', label: '空列', value: 'col_empty' },
    ]
    const cols = [makeCol('col_empty', '空列', [''])]
    const result = buildAllFileNames(entries, segments, cols, cols, [['']])
    expect(result[0]!.status).toBe('manual')
  })
})

/* ==================== detectConflicts ==================== */
describe('detectConflicts', () => {
  it('无冲突时不标记', () => {
    const entries: FileEntry[] = [
      { originalName: 'a.txt', name: 'a', extension: '.txt', newName: 'x', status: 'ready' },
      { originalName: 'b.txt', name: 'b', extension: '.txt', newName: 'y', status: 'ready' },
    ]
    const result = detectConflicts(entries)
    expect(result.every((e) => e.status !== 'conflict')).toBe(true)
  })

  it('同名文件标记为冲突', () => {
    const entries: FileEntry[] = [
      { originalName: 'a.txt', name: 'a', extension: '.txt', newName: 'same', status: 'ready' },
      { originalName: 'b.txt', name: 'b', extension: '.txt', newName: 'same', status: 'ready' },
    ]
    const result = detectConflicts(entries)
    expect(result[0]!.status).toBe('conflict')
    expect(result[1]!.status).toBe('conflict')
  })

  it('不同后缀的同名不算冲突', () => {
    const entries: FileEntry[] = [
      { originalName: 'a.jpg', name: 'a', extension: '.jpg', newName: 'x', status: 'ready' },
      { originalName: 'a.png', name: 'a', extension: '.png', newName: 'x', status: 'ready' },
    ]
    const result = detectConflicts(entries)
    // 同名但后缀不同，fullName 也不同，所以不算冲突
    expect(result[0]!.status).toBe('ready')
    expect(result[1]!.status).toBe('ready')
  })
})

/* ==================== generateCandidates ==================== */
describe('generateCandidates', () => {
  it('生成候选文件名', () => {
    const entries: FileEntry[] = [
      { originalName: 'old.txt', name: 'old', extension: '.txt', newName: 'conflict', status: 'conflict' },
    ]
    const cols = [makeCol('c1', '姓名', ['张三'])]
    const candidates = generateCandidates(0, entries, cols, 0)
    // 应包含原始文件名
    expect(candidates.some((c) => c.includes('old.txt'))).toBe(true)
    // 应包含带数字后缀的变体
    expect(candidates.some((c) => c.includes('_1'))).toBe(true)
  })
})

/* ==================== getDefaultConnectors ==================== */
describe('getDefaultConnectors', () => {
  it('返回默认连接符列表', () => {
    const connectors = getDefaultConnectors()
    expect(connectors.length).toBeGreaterThanOrEqual(4)
    expect(connectors.some((c) => c.value === '-')).toBe(true)
    expect(connectors.some((c) => c.value === '_')).toBe(true)
    expect(connectors.some((c) => c.value === ' ')).toBe(true)
    expect(connectors.some((c) => c.value === '.')).toBe(true)
  })
})
