import { describe, expect, it } from 'vitest'
import { matchFiles, normalizeForMatch, rowLabel, stripExtension } from '../matching'
import type { FormatSegment, RosterData } from '../types'

const roster: RosterData = {
  headers: ['姓名', '学号', '班级'],
  rows: [
    ['张三', '01', '三班'],
    ['李四', '02', '三班'],
    ['王五', '03', '四班'],
  ],
  source: 'csv',
}

const segments: FormatSegment[] = [
  { id: 'f1', kind: 'field', value: '姓名' },
  { id: 's1', kind: 'separator', value: '_' },
  { id: 'f2', kind: 'field', value: '学号' },
]

describe('normalizeForMatch', () => {
  it('忽略大小写、空白与常见分隔符', () => {
    expect(normalizeForMatch(' 张 三_01 ')).toBe('张三01')
    expect(normalizeForMatch('Zhang San-01')).toBe('zhangsan01')
  })
})

describe('stripExtension', () => {
  it('只去掉最后一段扩展名', () => {
    expect(stripExtension('张三.docx')).toBe('张三')
    expect(stripExtension('张三.tar.gz')).toBe('张三.tar')
    expect(stripExtension('张三')).toBe('张三')
    expect(stripExtension('.gitignore')).toBe('.gitignore')
  })
})

describe('matchFiles', () => {
  it('按文件名命中唯一学生并生成新名字', () => {
    const [result] = matchFiles(['张三的作业.docx'], roster, ['姓名'], segments)
    expect(result.status).toBe('matched')
    expect(result.rowIndex).toBe(0)
    expect(result.candidateRows).toEqual([0])
    expect(result.newName).toBe('张三_01')
  })

  it('关键字优先级更高的列先参与匹配', () => {
    // 文件名同时含「三班」与「李四」，姓名列优先级更高，因此命中李四。
    const [result] = matchFiles(['三班-李四.docx'], roster, ['姓名', '班级'], segments)
    expect(result.status).toBe('matched')
    expect(result.rowIndex).toBe(1)
    expect(result.matchedKeywords).toEqual(['姓名', '班级'])
  })

  it('命中的关键字越多越可信', () => {
    // 两个「三班」，但文件名带学号 02，学号命中的那行胜出。
    const [result] = matchFiles(['02-三班.docx'], roster, ['姓名', '学号', '班级'], segments)
    expect(result.rowIndex).toBe(1)
  })

  it('同分候选无法区分时标记为 duplicate', () => {
    const sameName: RosterData = {
      headers: ['姓名'],
      rows: [['张三'], ['张三']],
      source: 'csv',
    }
    const [result] = matchFiles(['张三.docx'], sameName, ['姓名'], segments)
    expect(result.status).toBe('duplicate')
    expect(result.candidateRows).toEqual([0, 1])
    expect(result.newName).toBeUndefined()
  })

  it('两个文件抢同一个学生时全部降级为 duplicate', () => {
    const results = matchFiles(['张三.docx', '张三的作业.pdf'], roster, ['姓名'], segments)
    expect(results.map((item) => item.status)).toEqual(['duplicate', 'duplicate'])
    expect(results.every((item) => item.rowIndex === 0)).toBe(true)
  })

  it('没有命中任何关键字时是 unmatched', () => {
    const [result] = matchFiles(['无关文件.docx'], roster, ['姓名'], segments)
    expect(result.status).toBe('unmatched')
    expect(result.rowIndex).toBe(-1)
  })

  it('没有花名册或没勾选关键字时全部 unmatched', () => {
    expect(matchFiles(['张三.docx'], null, ['姓名'], segments)[0].status).toBe('unmatched')
    expect(matchFiles(['张三.docx'], roster, [], segments)[0].status).toBe('unmatched')
  })

  it('关键字列不在花名册里时按未勾选处理', () => {
    expect(matchFiles(['张三.docx'], roster, ['不存在的列'], segments)[0].status).toBe('unmatched')
  })
})

describe('rowLabel', () => {
  it('按关键字顺序拼接取值', () => {
    expect(rowLabel(roster, 0, ['姓名', '学号'])).toBe('张三 · 01')
    expect(rowLabel(roster, 0, ['不存在的列'])).toBe('未知行')
    expect(rowLabel(roster, 99, ['姓名'])).toBe('未知行')
  })
})
