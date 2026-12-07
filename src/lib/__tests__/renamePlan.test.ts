import { describe, expect, it } from 'vitest'
import { addDuplicateSuffix, assignTargetNames, buildRenamePlan, plannedTarget } from '../renamePlan'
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

describe('addDuplicateSuffix', () => {
  it('保留扩展名插入编号', () => {
    expect(addDuplicateSuffix('张三.docx', 2)).toBe('张三(2).docx')
    expect(addDuplicateSuffix('张三', 3)).toBe('张三(3)')
  })
})

describe('assignTargetNames', () => {
  it('按文件清单顺序给重名文件编号', () => {
    const targets = assignTargetNames(
      ['张三b.docx', '张三a.docx'],
      [mapping('张三b.docx', 0), mapping('张三a.docx', 0)],
      roster,
      segments,
    )
    expect(targets.map((item) => item.target)).toEqual(['张三_01.docx', '张三_01(1).docx'])
    expect(targets.map((item) => item.duplicateIndex)).toEqual([0, 1])
  })

  it('未映射文件保持原名，并把名字占住', () => {
    const targets = assignTargetNames(
      ['张三a.docx', '张三_01.docx'],
      [mapping('张三a.docx', 0)],
      roster,
      segments,
    )
    expect(targets[0].target).toBe('张三_01(1).docx')
    expect(targets[1]).toEqual({
      fileName: '张三_01.docx',
      target: '',
      rawTarget: '',
      duplicateIndex: 0,
    })
  })

  it('自定义名称相同也会自动编号', () => {
    const targets = assignTargetNames(
      ['a.pdf', 'b.pdf'],
      [mapping('a.pdf', -1, '张三 补交'), mapping('b.pdf', -1, '张三 补交')],
      roster,
      segments,
    )
    expect(targets.map((item) => item.target)).toEqual(['张三 补交.pdf', '张三 补交(1).pdf'])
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
    expect(plan.problems[0]).toEqual({ code: 'UNMAPPED', fileName: 'a.docx' })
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

  it('两个文件算出同一个新名字时自动追加编号', () => {
    const plan = buildRenamePlan(
      ['张三a.docx', '张三b.docx'],
      [mapping('张三a.docx', 0), mapping('张三b.docx', 0)],
      roster,
      segments,
    )
    expect(plan.problems).toEqual([])
    expect(plan.pairs).toEqual([
      { from: '张三a.docx', to: '张三_01.docx' },
      { from: '张三b.docx', to: '张三_01(1).docx' },
    ])
    expect(plan.duplicateCount).toBe(1)
  })

  it('目标名撞上不参与改名的现有文件时也自动编号', () => {
    const plan = buildRenamePlan(
      ['张三a.docx', '张三_01.docx'],
      [mapping('张三a.docx', 0)],
      roster,
      segments,
    )
    expect(plan.pairs).toEqual([{ from: '张三a.docx', to: '张三_01(1).docx' }])
    // 没有映射的那个文件仍然进入问题列表
    expect(plan.problems).toEqual([{ code: 'UNMAPPED', fileName: '张三_01.docx' }])
    expect(plan.duplicateCount).toBe(1)
  })

  it('三个文件重名时依次编号', () => {
    const plan = buildRenamePlan(
      ['张三a.docx', '张三b.docx', '张三c.docx'],
      [mapping('张三a.docx', 0), mapping('张三b.docx', 0), mapping('张三c.docx', 0)],
      roster,
      segments,
    )
    expect(plan.pairs.map((pair) => pair.to)).toEqual([
      '张三_01.docx',
      '张三_01(1).docx',
      '张三_01(2).docx',
    ])
    expect(plan.duplicateCount).toBe(2)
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
    expect(plan.problems[0].code).toBe('EMPTY_TARGET')
  })
})
