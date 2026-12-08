import { describe, expect, it } from 'vitest'
import { basenameOf, extensionOf, formatBytes, parseFileList } from '../fileList'

describe('parseFileList', () => {
  it('按行拆分并去空行', () => {
    expect(parseFileList(' 张三.docx \r\n\r\n 李四.docx\n\n王五.pdf')).toEqual([
      '张三.docx',
      '李四.docx',
      '王五.pdf',
    ])
  })

  it('带路径的行只保留文件名', () => {
    expect(parseFileList('C:\\作业\\张三.docx\n/mnt/home/李四.pdf')).toEqual(['张三.docx', '李四.pdf'])
  })

  it('重复的文件名只保留第一次出现', () => {
    expect(parseFileList('张三.docx\n张三.docx\n李四.docx')).toEqual(['张三.docx', '李四.docx'])
  })

  it('空内容返回空数组', () => {
    expect(parseFileList('')).toEqual([])
    expect(parseFileList('\n \n\t\n')).toEqual([])
  })
})

describe('basenameOf', () => {
  it('处理正斜杠、反斜杠与纯文件名', () => {
    expect(basenameOf('  a/b/c.txt ')).toBe('c.txt')
    expect(basenameOf('a\\b\\c.txt')).toBe('c.txt')
    expect(basenameOf('c.txt')).toBe('c.txt')
    expect(basenameOf('   ')).toBe('')
  })
})

describe('extensionOf', () => {
  it('返回小写扩展名', () => {
    expect(extensionOf('张三.DOCX')).toBe('.docx')
    expect(extensionOf('张三')).toBe('')
    expect(extensionOf('.gitignore')).toBe('')
  })
})

describe('formatBytes', () => {
  it('按 B / KB / MB 展示', () => {
    expect(formatBytes(512)).toBe('512 B')
    expect(formatBytes(2048)).toBe('2.0 KB')
    expect(formatBytes(5 * 1024 * 1024)).toBe('5.0 MB')
  })

  it('拿不到大小时返回空串', () => {
    expect(formatBytes(undefined)).toBe('')
    expect(formatBytes(Number.NaN)).toBe('')
  })
})
