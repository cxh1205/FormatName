import { describe, expect, it } from 'vitest'
import {
  buildNewName,
  defaultFormatSegments,
  describeFormat,
  hasFieldSegment,
  rowValues,
  sanitizeFileName,
} from '../naming'
import type { FormatSegment } from '../types'

const seg = (kind: 'field' | 'separator', value: string): FormatSegment => ({
  id: `${kind}-${value}`,
  kind,
  value,
})

describe('buildNewName', () => {
  it('按字段与分隔符拼出新文件名', () => {
    const segments = [seg('field', '姓名'), seg('separator', '-'), seg('field', '学号')]
    expect(buildNewName(segments, { 姓名: '张三', 学号: '01' })).toBe('张三-01')
  })

  it('字段缺失时去掉首尾分隔符', () => {
    const segments = [seg('field', '姓名'), seg('separator', '-'), seg('field', '学号')]
    expect(buildNewName(segments, { 姓名: '', 学号: '01' })).toBe('01')
    expect(buildNewName(segments, { 姓名: '张三', 学号: '' })).toBe('张三')
  })

  it('去掉文件名字符集里的非法字符', () => {
    const segments = [seg('field', '姓名'), seg('separator', ':'), seg('field', '学号')]
    expect(buildNewName(segments, { 姓名: '张/三', 学号: '0*1' })).toBe('张三01')
  })

  it('压缩空白并去掉首尾点与空格', () => {
    const segments = [seg('field', '姓名'), seg('separator', ' '), seg('field', '学号')]
    expect(buildNewName(segments, { 姓名: ' 张  三 ', 学号: ' 01. ' })).toBe('张 三 01')
  })

  it('没有段时返回空串', () => {
    expect(buildNewName([], {})).toBe('')
  })
})

describe('sanitizeFileName', () => {
  it('去掉非法字符、首尾点与空白', () => {
    expect(sanitizeFileName(' .张三?. ')).toBe('张三')
    expect(sanitizeFileName('a/b\\c:d*e?f"g<h>i|j')).toBe('abcdefghij')
  })

  it('限制长度到 120 个字符', () => {
    expect(sanitizeFileName('张'.repeat(200))).toHaveLength(120)
  })
})

describe('格式辅助函数', () => {
  it('hasFieldSegment 只认有效字段', () => {
    expect(hasFieldSegment([seg('separator', '-')])).toBe(false)
    expect(hasFieldSegment([seg('field', '姓名')])).toBe(true)
    expect(hasFieldSegment([seg('field', '  ')])).toBe(false)
  })

  it('默认格式用下划线连接全部关键字', () => {
    const segments = defaultFormatSegments(['姓名', '学号'])
    expect(segments).toHaveLength(3)
    expect(segments.map((item) => item.kind)).toEqual(['field', 'separator', 'field'])
    expect(segments[1].value).toBe('_')
    expect(new Set(segments.map((item) => item.id)).size).toBe(3)
  })

  it('describeFormat 把字段包成花括号', () => {
    expect(describeFormat([seg('field', '姓名'), seg('separator', '-'), seg('field', '学号')])).toBe(
      '{姓名}-{学号}',
    )
  })

  it('rowValues 按表头取值并裁剪空白', () => {
    expect(rowValues(['姓名', '学号'], [' 张三 ', '01'])).toEqual({ 姓名: '张三', 学号: '01' })
    expect(rowValues(['姓名', '学号'], ['张三'])).toEqual({ 姓名: '张三', 学号: '' })
  })
})
