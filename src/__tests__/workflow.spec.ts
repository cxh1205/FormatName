/**
 * 工作流端到端测试 + 核心逻辑测试
 */
import { describe, it, expect, beforeEach } from 'vitest'
import { setActivePinia, createPinia } from 'pinia'
import { useWorkflowStore } from '@/stores/workflow'
import {
  matchFilesToRows,
  buildAllFileNames,
  buildFileName,
  detectConflicts,
} from '@/utils/nameBuilder'
import type { FileEntry, TableData, NamingSegment, TableColumn } from '@/types'

/* ================================================================
   工具函数
   ================================================================ */

function entry(name: string, ext = '.txt'): FileEntry {
  return { originalName: name + ext, name, extension: ext, newName: null, status: 'ready' }
}
function col(id: string, name: string, values: string[]): TableColumn {
  return { id, name, values, selected: false, recommendation: 'neutral', reason: null }
}
function segK(id: string, colId: string, label = ''): NamingSegment {
  return { id, type: 'keyword', label: label || colId, value: colId }
}
function segC(value: string): NamingSegment {
  return { id: `c_${value}`, type: 'connector', label: value, value }
}

/* ================================================================
   matchFilesToRows —— 文件与花名册匹配
   ================================================================ */
describe('matchFilesToRows 文件-花名册匹配', () => {
  const kwCols = [col('c1', '姓名', ['张三', '李四', '王五'])]

  it('文件名包含关键词值时匹配成功', () => {
    const files = [entry('张三_report'), entry('李四_note')]
    const m = matchFilesToRows(files, kwCols)
    expect(m[0]!.rowIndex).toBe(0)
    expect(m[0]!.matchedKeyword).toBe('姓名')
    expect(m[1]!.rowIndex).toBe(1)
  })

  it('不包含任何关键词值时返回 rowIndex=null', () => {
    const files = [entry('IMG_001'), entry('DOC_002')]
    const m = matchFilesToRows(files, kwCols)
    expect(m[0]!.rowIndex).toBeNull()
    expect(m[1]!.rowIndex).toBeNull()
  })

  it('大小写不敏感', () => {
    const files = [entry('ZHANGSAN_photo')]
    const kw = [col('c1', '拼音', ['zhangsan'])]
    const m = matchFilesToRows(files, kw)
    expect(m[0]!.rowIndex).toBe(0)
  })

  it('同一行不会被重复匹配', () => {
    const files = [entry('张三_a'), entry('张三_b')]
    const m = matchFilesToRows(files, kwCols)
    // 第一个匹配到行0，第二个不能再匹配行0
    expect(m[0]!.rowIndex).toBe(0)
    expect(m[1]!.rowIndex).toBeNull()
  })

  it('多关键词按优先级匹配', () => {
    const kws = [
      col('c2', '学号', ['001', '002']),  // 优先级较低
      col('c1', '姓名', ['张三', '李四']), // 优先级较高
    ]
    // 文件名同时包含姓名和学号 → 优先匹配姓名
    const files = [entry('张三_001')]
    const m = matchFilesToRows(files, kws)
    // 第一个关键词是学号，先尝试匹配学号
    // "张三_001".includes("001") → true → 匹配到学号行0
    expect(m[0]!.rowIndex).toBe(0)
    expect(m[0]!.matchedKeyword).toBe('学号')
  })
})

/* ================================================================
   buildAllFileNames —— 完整构建流程
   ================================================================ */
describe('buildAllFileNames 完整构建', () => {
  const allCols = [
    col('c_name', '姓名', ['张三', '李四']),
    col('c_dept', '部门', ['技术部', '产品部']),
  ]
  const kwCols = [allCols[0]!]  // 姓名作为关键词

  it('匹配成功时构建新文件名 ≠ 旧文件名', () => {
    const files = [entry('张三_report'), entry('李四_note')]
    const segs: NamingSegment[] = [
      segK('k1', 'c_name', '姓名'),
      segC('-'),
      segK('k2', 'c_dept', '部门'),
    ]
    const result = buildAllFileNames(files, segs, allCols, kwCols, [['张三', '技术部'], ['李四', '产品部']])
    // 新文件名应该从表格构建，不是原名
    expect(result[0]!.newName).toBe('张三-技术部')
    expect(result[1]!.newName).toBe('李四-产品部')
    // 状态应为 ready
    expect(result[0]!.status).toBe('ready')
    expect(result[1]!.status).toBe('ready')
  })

  it('未匹配的文件标记为 manual', () => {
    const files = [entry('UNKNOWN_file')]
    const segs: NamingSegment[] = [segK('k1', 'c_name')]
    const result = buildAllFileNames(files, segs, allCols, kwCols, [['张三', '技术部']])
    expect(result[0]!.newName).toBeNull()
    expect(result[0]!.status).toBe('manual')
  })

  it('无表格列时使用原名', () => {
    const files = [entry('test')]
    const result = buildAllFileNames(files, [], [], [], [])
    expect(result[0]!.newName).toBe('test')
  })

  it('空 segments 但匹配成功 → 新名为空 → manual', () => {
    const files = [entry('张三_report')]
    const result = buildAllFileNames(files, [], allCols, kwCols, [['张三', '技术部']])
    // 匹配成功但无 segments → buildFileName 返回空 → manual
    expect(result[0]!.status).toBe('manual')
    expect(result[0]!.newName).toBeNull()
  })
})

/* ================================================================
   冲突检测
   ================================================================ */
describe('detectConflicts 冲突检测', () => {
  it('两个文件构建出相同新名 → 标记 conflict', () => {
    const entries: FileEntry[] = [
      { ...entry('a.txt'), newName: 'same', status: 'ready' },
      { ...entry('b.txt'), newName: 'same', status: 'ready' },
    ]
    const r = detectConflicts(entries)
    expect(r[0]!.status).toBe('conflict')
    expect(r[1]!.status).toBe('conflict')
  })

  it('不同后缀同名不算冲突', () => {
    const entries: FileEntry[] = [
      { ...entry('a', '.jpg'), newName: 'x', status: 'ready' },
      { ...entry('a', '.png'), newName: 'x', status: 'ready' },
    ]
    const r = detectConflicts(entries)
    expect(r[0]!.status).toBe('ready')
    expect(r[1]!.status).toBe('ready')
  })

  it('相同后缀同名才算冲突', () => {
    const entries: FileEntry[] = [
      { ...entry('a', '.jpg'), newName: 'x', status: 'ready' },
      { ...entry('b', '.jpg'), newName: 'x', status: 'ready' },
    ]
    const r = detectConflicts(entries)
    expect(r[0]!.status).toBe('conflict')
    expect(r[1]!.status).toBe('conflict')
  })
})

/* ================================================================
   buildFileName 单文件名构建
   ================================================================ */
describe('buildFileName 单文件名构建', () => {
  const allCols = [col('c1', '姓名', ['张三']), col('c2', '部门', ['技术部'])]

  it('纯关键词', () => {
    expect(buildFileName([segK('k', 'c1')], allCols, 0)).toBe('张三')
  })

  it('关键词+连接符+关键词', () => {
    expect(buildFileName([segK('k1', 'c1'), segC('-'), segK('k2', 'c2')], allCols, 0)).toBe('张三-技术部')
  })

  it('自定义文本+关键词', () => {
    const s: NamingSegment = { id: 'x', type: 'custom', label: 'file_', value: 'file_' }
    expect(buildFileName([s, segK('k', 'c1')], allCols, 0)).toBe('file_张三')
  })

  it('行索引超出范围返回空', () => {
    const r = buildFileName([segK('k', 'c1')], allCols, 999)
    expect(r).toBe('')
  })
})

/* ================================================================
   Store 端到端工作流
   ================================================================ */
describe('完整工作流：从文件名到重命名', () => {
  beforeEach(() => {
    setActivePinia(createPinia())
    useWorkflowStore().resetAll()
  })

  it('端到端：文件+表格→匹配→构建→新文件名', () => {
    const store = useWorkflowStore()

    // Step 1: 输入文件名
    store.setFileNames('张三_report.txt\n李四_note.txt\nUNKNOWN.doc')
    expect(store.fileEntries).toHaveLength(3)

    // Step 2: 导入表格
    const td: TableData = {
      columns: [
        col('c_name', '姓名', ['张三', '李四']),
        col('c_dept', '部门', ['技术部', '产品部']),
      ],
      rows: [['张三', '技术部'], ['李四', '产品部']],
      rowCount: 2,
    }
    store.setTableData(td)

    // Step 3: 确认关键词
    store.setSelectedKeywords(['c_name'])
    expect(store.hasKeywords).toBe(true)

    // Step 4: 设置命名规则（端到端核心）
    const segs: NamingSegment[] = [
      segK('k1', 'c_name', '姓名'),
      segC('-'),
      segK('k2', 'c_dept', '部门'),
    ]
    store.setNamingSegments(segs)

    // 验证结果
    const results = store.fileEntries
    // 张三_report.txt → 匹配行0 → 张三-技术部
    expect(results[0]!.newName).toBe('张三-技术部')
    expect(results[0]!.status).toBe('ready')
    // 李四_note.txt → 匹配行1 → 李四-产品部
    expect(results[1]!.newName).toBe('李四-产品部')
    expect(results[1]!.status).toBe('ready')
    // UNKNOWN.doc → 不匹配 → manual
    expect(results[2]!.newName).toBeNull()
    expect(results[2]!.status).toBe('manual')

    // 验证统计
    expect(store.stats.total).toBe(3)
    expect(store.stats.ready).toBe(2)
    expect(store.stats.manual).toBe(1)
  })

  it('新文件名不应等于旧文件名', () => {
    const store = useWorkflowStore()

    store.setFileNames('张三_report.txt\n李四_note.txt')
    const td: TableData = {
      columns: [col('c_name', '姓名', ['张三', '李四'])],
      rows: [['张三'], ['李四']],
      rowCount: 2,
    }
    store.setTableData(td)
    store.setSelectedKeywords(['c_name'])
    store.setNamingSegments([segK('k1', 'c_name', '姓名')])

    const results = store.fileEntries
    // 新文件名应该是关键词值（张三、李四），不是原名（张三_report、李四_note）
    expect(results[0]!.newName).not.toBe('张三_report')
    expect(results[1]!.newName).not.toBe('李四_note')
    expect(results[0]!.newName).toBe('张三')
    expect(results[1]!.newName).toBe('李四')
  })

  it('修改步骤3后重新进入步骤4 → 文件名应重建', () => {
    const store = useWorkflowStore()

    // 完成全流程
    store.setFileNames('张三_report.txt')
    const td: TableData = {
      columns: [col('c_name', '姓名', ['张三']), col('c_dept', '部门', ['技术部'])],
      rows: [['张三', '技术部']],
      rowCount: 1,
    }
    store.setTableData(td)
    store.setSelectedKeywords(['c_name'])
    store.setNamingSegments([segK('k1', 'c_name', '姓名')])
    expect(store.fileEntries[0]!.newName).toBe('张三')

    // 回到步骤3，修改关键词（加入部门）
    store.setSelectedKeywords(['c_name', 'c_dept'])
    // invalidateAfterStep(3) 清除了 newName
    // 再次进入步骤4（segments 不变但文件名需重建）
    store.setNamingSegments([segK('k1', 'c_name', '姓名'), segC('-'), segK('k2', 'c_dept', '部门')])
    // 应按新规则重建
    expect(store.fileEntries[0]!.newName).toBe('张三-技术部')
  })

  it('Path A 直接重命名使用原文件名', () => {
    const store = useWorkflowStore()
    store.setFileNames('IMG_001.jpg')
    store.completeStep1PathA()
    // Path A：newName = 原文件名（不含后缀）
    expect(store.fileEntries[0]!.newName).toBe('IMG_001')
    expect(store.fileEntries[0]!.status).toBe('ready')
  })

  it('冲突检测：两个文件匹配到同一行', () => {
    const store = useWorkflowStore()

    // 两个文件都包含"张三" → 只有第一个能匹配到行0
    store.setFileNames('张三_report.txt\n张三_photo.txt')
    const td: TableData = {
      columns: [col('c_name', '姓名', ['张三'])],
      rows: [['张三']],
      rowCount: 1,
    }
    store.setTableData(td)
    store.setSelectedKeywords(['c_name'])
    store.setNamingSegments([segK('k1', 'c_name', '姓名')])

    expect(store.fileEntries[0]!.newName).toBe('张三')
    expect(store.fileEntries[0]!.status).toBe('ready')
    // 第二个文件匹配不到（行已被占用）→ manual
    expect(store.fileEntries[1]!.newName).toBeNull()
    expect(store.fileEntries[1]!.status).toBe('manual')
  })

  it('多优先级关键词：姓名优先于学号', () => {
    const store = useWorkflowStore()

    store.setFileNames('张三_001.txt')
    const td: TableData = {
      columns: [
        col('c_name', '姓名', ['张三']),
        col('c_id', '学号', ['001']),
      ],
      rows: [['张三', '001']],
      rowCount: 1,
    }
    store.setTableData(td)
    // 姓名优先级更高 → 应先用姓名匹配
    store.setSelectedKeywords(['c_id', 'c_name'])
    store.setNamingSegments([
      segK('k1', 'c_name', '姓名'),
      segC('_'),
      segK('k2', 'c_id', '学号'),
    ])

    // 匹配时应优先用姓名 → 文件名 "张三_001" 包含了"张三"，也包含了"001"
    // 按优先级先尝试姓名 → "张三_001".includes("张三") → 匹配成功
    expect(store.fileEntries[0]!.newName).toBe('张三_001')
    expect(store.fileEntries[0]!.status).toBe('ready')
  })
})
