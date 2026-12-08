import { describe, expect, it } from 'vitest'
import { naturalCompare, naturalSortBy } from '../naturalSort'

describe('naturalCompare', () => {
  it('数字段按数值比较', () => {
    const files = ['file10.txt', 'file2.txt', 'file1.txt']
    expect([...files].sort(naturalCompare)).toEqual(['file1.txt', 'file2.txt', 'file10.txt'])
  })

  it('中文前缀里的数字也按数值', () => {
    expect(['第10章', '第2章', '第1章'].sort(naturalCompare)).toEqual(['第1章', '第2章', '第10章'])
    expect(['a10b', 'a2b', 'a1b'].sort(naturalCompare)).toEqual(['a1b', 'a2b', 'a10b'])
  })

  it('数字段排在文字段前面', () => {
    expect(naturalCompare('1.txt', 'a.txt')).toBeLessThan(0)
    expect(naturalCompare('张三2.docx', '张三10.docx')).toBeLessThan(0)
  })

  it('数值相同时前导零少的在前', () => {
    expect(['0003.txt', '3.txt', '0010.txt'].sort(naturalCompare)).toEqual([
      '3.txt',
      '0003.txt',
      '0010.txt',
    ])
  })

  it('忽略大小写，完全相等返回 0', () => {
    expect(naturalCompare('a.txt', 'B.txt')).toBeLessThan(0)
    expect(naturalCompare('A.txt', 'a.txt')).toBe(0)
  })
})

describe('naturalSortBy', () => {
  it('按字段排序并保持稳定', () => {
    const items = [
      { name: 'file10.txt', id: 1 },
      { name: 'b.txt', id: 2 },
      { name: 'file2.txt', id: 3 },
      { name: 'b.txt', id: 4 },
    ]
    expect(naturalSortBy(items, (item) => item.name)).toEqual([
      { name: 'b.txt', id: 2 },
      { name: 'b.txt', id: 4 },
      { name: 'file2.txt', id: 3 },
      { name: 'file10.txt', id: 1 },
    ])
  })
})
