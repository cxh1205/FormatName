import fs from 'node:fs'
import os from 'node:os'
import path from 'node:path'
import { afterEach, describe, expect, it } from 'vitest'
import { importRosterFile } from '../roster'

const cleanup: string[] = []

afterEach(() => {
  while (cleanup.length > 0) fs.rmSync(cleanup.pop() as string, { recursive: true, force: true })
})

describe('importRosterFile', () => {
  it('导入 CSV 并识别表头', async () => {
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'fmn-roster-'))
    cleanup.push(dir)
    const file = path.join(dir, 'roster.csv')
    fs.writeFileSync(file, '姓名,学号\n张三,001\n李四,002\n', 'utf8')

    const roster = await importRosterFile(file, true)
    expect(roster.headers).toEqual(['姓名', '学号'])
    expect(roster.rows).toEqual([
      ['张三', '001'],
      ['李四', '002'],
    ])
  })

  it('不支持的文件类型报错', async () => {
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'fmn-roster-'))
    cleanup.push(dir)
    const file = path.join(dir, 'roster.txt')
    fs.writeFileSync(file, 'not a table', 'utf8')

    await expect(importRosterFile(file, true)).rejects.toThrow(/不支持的文件类型/)
  })
})
