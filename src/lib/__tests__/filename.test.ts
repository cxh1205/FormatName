import { describe, expect, it } from 'vitest'
import {
  displayChar,
  findColumnIssues,
  hasIllegalChars,
  illegalCharsIn,
  illegalCharsLabel,
} from '../filename'
import type { RosterData } from '../types'

describe('illegalCharsIn', () => {
  it('找出文件名不支持的字符并去重', () => {
    expect(illegalCharsIn('张三/李四:01?')).toEqual(['/', ':', '?'])
    expect(illegalCharsIn('正常名字')).toEqual([])
    expect(illegalCharsIn('a\\b*c"d<e>f|g')).toEqual(['\\', '*', '"', '<', '>', '|'])
  })

  it('控制字符也视为非法，并显示成 U+ 编码', () => {
    expect(illegalCharsIn('a\u0001b')).toEqual(['\u0001'])
    expect(displayChar('\u0001')).toBe('U+0001')
    expect(illegalCharsLabel(['/', '?'])).toBe('/、?')
  })

  it('hasIllegalChars 是布尔入口', () => {
    expect(hasIllegalChars('a/b')).toBe(true)
    expect(hasIllegalChars('abc')).toBe(false)
  })
})

describe('findColumnIssues', () => {
  const roster: RosterData = {
    headers: ['姓名', '备注'],
    rows: [
      ['张三', 'a/b'],
      ['李四', '正常'],
      ['王五', 'c*d'],
    ],
    source: 'csv',
  }

  it('只报告含非法字符的列，并统计单元格数', () => {
    const issues = findColumnIssues(roster)
    expect(issues.has('姓名')).toBe(false)
    const remark = issues.get('备注')
    expect(remark?.invalidCells).toBe(2)
    expect(remark?.chars).toEqual(['/', '*'])
    expect(remark?.message).toContain('2 个单元格')
    expect(remark?.message).toContain('/')
  })

  it('空花名册没有 issue', () => {
    expect(findColumnIssues(null).size).toBe(0)
    expect(findColumnIssues({ headers: ['姓名'], rows: [], source: 'csv' }).size).toBe(0)
  })
})
