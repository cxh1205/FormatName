import { describe, expect, it } from 'vitest'
import { boolFlag, firstFlag, listFlag, parseArgs, strFlag } from '../args'

describe('parseArgs', () => {
  it('解析子命令与位置参数', () => {
    const parsed = parseArgs(['roster', '名单.csv', '--json'])
    expect(parsed.command).toBe('roster')
    expect(parsed.positionals).toEqual(['名单.csv'])
    expect(boolFlag(parsed, 'json')).toBe(true)
  })

  it('带值选项支持空格与等号两种写法', () => {
    const spaced = parseArgs(['files', '--folder', 'D:/作业'])
    const equals = parseArgs(['files', '--folder=D:/作业'])
    expect(strFlag(spaced, 'folder')).toBe('D:/作业')
    expect(strFlag(equals, 'folder')).toBe('D:/作业')
  })

  it('可重复选项收集成数组', () => {
    const parsed = parseArgs(['map', '--set', 'a=1', '--set', 'b=2'])
    expect(listFlag(parsed, 'set')).toEqual(['a=1', 'b=2'])
    expect(firstFlag(parsed, 'set')).toBe('a=1')
  })

  it('布尔选项缺省为 true', () => {
    const parsed = parseArgs(['run', '--yes'])
    expect(boolFlag(parsed, 'yes')).toBe(true)
    expect(boolFlag(parsed, 'dry-run')).toBe(false)
  })
})
