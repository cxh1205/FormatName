import { describe, expect, it } from 'vitest'
import { parseFormatTemplate, presetById, FORMAT_PRESETS } from '../format'
import type { RosterData } from '../../../src/lib/types'

const roster: RosterData = {
  headers: ['姓名', '学号', '班级'],
  rows: [['张三', '0001', '一班'], ['李四', '0002', '二班']],
  source: 'csv',
}

describe('parseFormatTemplate', () => {
  it('解析字段与分隔符', () => {
    const segments = parseFormatTemplate('{姓名}-{学号}', roster.headers)
    expect(segments.map((segment) => (segment.kind === 'field' ? `{${segment.value}}` : segment.value)).join('')).toBe('{姓名}-{学号}')
  })

  it('连续字段拼接，分隔符原样保留', () => {
    const segments = parseFormatTemplate('作业-{姓名}{学号}', roster.headers)
    expect(segments.some((segment) => segment.kind === 'field' && segment.value === '姓名')).toBe(true)
    expect(segments.some((segment) => segment.kind === 'separator' && segment.value === '作业-')).toBe(true)
  })

  it('字段不在表头时报错', () => {
    expect(() => parseFormatTemplate('{昵称}', roster.headers)).toThrow(/不在花名册表头/)
  })

  it('空模板与无字段模板报错', () => {
    expect(() => parseFormatTemplate('   ', roster.headers)).toThrow(/不能为空/)
    expect(() => parseFormatTemplate('---', roster.headers)).toThrow(/至少需要一个/)
  })
})

describe('FORMAT_PRESETS', () => {
  it('预设全部可构建，name_id 姓名在前', () => {
    const nameId = presetById('name_id')!.build(['学号', '姓名'], roster)!
    expect(nameId.map((segment) => segment.value)).toEqual(['姓名', '_', '学号'])
  })

  it('仅号码预设只取号码列', () => {
    const id = presetById('id')!.build(['姓名', '学号'], roster)!
    expect(id.map((segment) => segment.value)).toEqual(['学号'])
  })

  it('预设列表包含五个可选 id', () => {
    expect(FORMAT_PRESETS.map((preset) => preset.id)).toEqual(['all', 'name_id', 'id_name', 'name', 'id'])
  })
})
