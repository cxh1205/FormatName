import { describe, expect, it } from 'vitest'
import { buildRenamePlan, plannedTarget } from '../renamePlan'
import type { FormatSegment, MappingPair, RosterData } from '../types'

const roster: RosterData = {
  headers: ['姓名', '学号'],
  rows: [
    ['张三', '01'],
    ['李四', '02'],
  ],
  source: 'csv',
}

const segments: FormatSegment[] = [
  { id: 'f1', kind: 'field', value: '姓名' },
  { id: 's1', kind: 'separator', value: '_' },
  { id: 'f2', kind: 'field', value: '学号' },
]

const mapping = (fileName: string, rowIndex: number, customName?: string): MappingPair =>
  customName === undefined ? { fileName, rowIndex } : { fileName, rowIndex, customName }

describe('plannedTarget', () => {
  it('按格式生成主名并保留原扩展名', () => {
    expect(plannedTarget('张三的作业.DOCX', mapping('张三的作业.DOCX', 0), roster, segments)).toBe('张三_01.DOCX')
  })

  it('自定义名称优先，且会清理非法字符', () => {
    expect(plannedTarget('乱名.pdf', mapping('乱名.pdf', -1, '张三/补交'), roster, segments)).toBe(
      '张三补交.pdf',
    )
  })

  it('没有映射、行号无效、缺花名册都返回空串', () => {
    expect(plannedTarget('a.docx', undefined, roster, segments)).toBe('')
    expect(plannedTarget('a.docx', mapping('a.docx', 99), roster, segments)).toBe('')
    expect(plannedTarget('a.docx', mapping('a.docx', 0), null, segments)).toBe('')
    expect(plannedTarget('a.docx', mapping('a.docx', -1), roster, segments)).toBe('')
  })
})

describe('buildRenamePlan', () => {
  it('把映射换算成 from → to', () => {
    const plan = buildRenamePlan(
      ['张三的作业.docx', '李四.docx'],
      [mapping('张三的作业.docx', 0), mapping('李四.docx', 1)],
      roster,
      segments,
    )
    expect(plan.problems).toEqual([])
    expect(plan.pairs).toEqual([
      { from: '张三的作业.docx', to: '张三_01.docx' },
      { from: '李四.docx', to: '李四_02.docx' },
    ])
  })

  it('没有映射的文件进入问题列表', () => {
    const plan = buildRenamePlan(['a.docx'], [], roster, segments)
    expect(plan.pairs).toEqual([])
    expect(plan.problems[0]).toEqual({ fileName: 'a.docx', reason: '还没有映射到学生' })
  })

  it('新名字与原名相同则不算改动', () => {
    const plan = buildRenamePlan(
      ['张三_01.docx'],
      [mapping('张三_01.docx', 0)],
      roster,
      segments,
    )
    expect(plan.pairs).toEqual([])
    expect(plan.problems).toEqual([])
  })

  it('两个文件算出同一个新名字时都拦下来', () => {
    const plan = buildRenamePlan(
      ['张三a.docx', '张三b.docx'],
      [mapping('张三a.docx', 0), mapping('张三b.docx', 0)],
      roster,
      segments,
    )
    expect(plan.pairs).toEqual([])
    expect(plan.problems).toHaveLength(2)
    expect(plan.problems[0].reason).toContain('同一个新名字')
  })

  it('目标名撞上不参与改名的现有文件时视为冲突', () => {
    const plan = buildRenamePlan(
      ['张三a.docx', '张三_01.docx'],
      [mapping('张三a.docx', 0)],
      roster,
      segments,
    )
    expect(plan.pairs).toEqual([])
    expect(
      plan.problems.some(
        (problem) => problem.fileName === '张三a.docx' && problem.reason === '目标文件名与现有文件冲突',
      ),
    ).toBe(true)
  })

  it('互换名字不算冲突（两边都在改名）', () => {
    const plan = buildRenamePlan(
      ['张三的作业.docx', '李四.docx'],
      [mapping('张三的作业.docx', 1), mapping('李四.docx', 0)],
      roster,
      segments,
    )
    expect(plan.problems).toEqual([])
    expect(plan.pairs).toHaveLength(2)
  })

  it('生成不出名字时给出原因', () => {
    const plan = buildRenamePlan(['a.docx'], [mapping('a.docx', -1)], roster, segments)
    expect(plan.problems[0].reason).toContain('生成不出新文件名')
  })
})
