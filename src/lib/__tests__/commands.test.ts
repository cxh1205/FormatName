import { describe, expect, it } from 'vitest'
import { generateCommands } from '../backend'
import type { RenamePlan } from '../types'

const plan: RenamePlan = {
  pairs: [
    { from: '张三 作业.docx', to: '张三_01.docx' },
    { from: '李四.docx', to: '李四_02.docx' },
  ],
}

describe('generateCommands', () => {
  it('Windows 生成 ren 命令', () => {
    expect(generateCommands(plan, 'windows')).toBe(
      ['ren "张三 作业.docx" "张三_01.docx"', 'ren "李四.docx" "李四_02.docx"'].join('\n'),
    )
  })

  it('macOS 生成 mv 命令', () => {
    expect(generateCommands(plan, 'macos')).toBe(
      ['mv -- "张三 作业.docx" "张三_01.docx"', 'mv -- "李四.docx" "李四_02.docx"'].join('\n'),
    )
  })

  it('Linux 生成 mv 命令', () => {
    expect(generateCommands(plan, 'linux')).toBe(
      ['mv -- "张三 作业.docx" "张三_01.docx"', 'mv -- "李四.docx" "李四_02.docx"'].join('\n'),
    )
  })

  it('POSIX 下转义命令替换符号', () => {
    const tricky: RenamePlan = { pairs: [{ from: 'a$(rm -rf).docx', to: 'b`x`.docx' }] }
    expect(generateCommands(tricky, 'linux')).toBe('mv -- "a\\$(rm -rf).docx" "b\\`x\\`.docx"')
  })

  it('Windows 下剔除双引号，避免命令被截断', () => {
    const tricky: RenamePlan = { pairs: [{ from: 'a"b.docx', to: 'c"d.docx' }] }
    expect(generateCommands(tricky, 'windows')).toBe('ren "ab.docx" "cd.docx"')
  })

  it('空计划返回空串', () => {
    expect(generateCommands({ pairs: [] }, 'windows')).toBe('')
  })
})
