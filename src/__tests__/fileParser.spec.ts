/**
 * 文件名解析工具测试
 */
import { describe, it, expect } from 'vitest'
import { parseFileNames, validateFileEntries, generateRenameCommands, generateRollbackCommands } from '@/utils/fileParser'
import type { FileEntry } from '@/types'

describe('parseFileNames', () => {
  it('正确解析单行文件名（含后缀）', () => {
    const result = parseFileNames('IMG_001.jpg')
    expect(result).toHaveLength(1)
    expect(result[0]).toMatchObject({
      originalName: 'IMG_001.jpg',
      name: 'IMG_001',
      extension: '.jpg',
    })
  })

  it('正确解析无后缀的文件名', () => {
    const result = parseFileNames('README')
    expect(result).toHaveLength(1)
    expect(result[0]).toMatchObject({
      originalName: 'README',
      name: 'README',
      extension: '',
    })
  })

  it('正确解析带多个点的文件名', () => {
    const result = parseFileNames('archive.tar.gz')
    expect(result).toHaveLength(1)
    expect(result[0]).toMatchObject({
      originalName: 'archive.tar.gz',
      name: 'archive.tar',
      extension: '.gz',
    })
  })

  it('正确解析多行文件名', () => {
    const result = parseFileNames('a.txt\nb.pdf\nc.jpg')
    expect(result).toHaveLength(3)
    expect(result[0]!.originalName).toBe('a.txt')
    expect(result[1]!.originalName).toBe('b.pdf')
    expect(result[2]!.originalName).toBe('c.jpg')
  })

  it('过滤空行', () => {
    const result = parseFileNames('a.txt\n\n  \nb.jpg\n')
    expect(result).toHaveLength(2)
  })

  it('去重保留顺序', () => {
    const result = parseFileNames('a.txt\nb.txt\na.txt')
    expect(result).toHaveLength(2)
  })

  it('处理隐藏文件（.开头）', () => {
    const result = parseFileNames('.gitignore')
    expect(result).toHaveLength(1)
    expect(result[0]!.name).toBe('.gitignore')
    expect(result[0]!.extension).toBe('')
  })

  it('所有条目状态初始为 ready', () => {
    const result = parseFileNames('a.txt\nb.txt')
    expect(result.every((e) => e.status === 'ready')).toBe(true)
    expect(result.every((e) => e.newName === null)).toBe(true)
  })
})

describe('validateFileEntries', () => {
  it('空数组返回无效', () => {
    const result = validateFileEntries([])
    expect(result.valid).toBe(false)
    expect(result.errors.length).toBeGreaterThan(0)
  })

  it('正常文件列表返回有效', () => {
    const entries: FileEntry[] = [
      { originalName: 'a.txt', name: 'a', extension: '.txt', newName: null, status: 'ready' },
      { originalName: 'b.txt', name: 'b', extension: '.txt', newName: null, status: 'ready' },
    ]
    const result = validateFileEntries(entries)
    expect(result.valid).toBe(true)
  })
})

describe('generateRenameCommands', () => {
  it('Windows 生成 PowerShell Rename-Item 命令', () => {
    const entries: FileEntry[] = [
      { originalName: 'old.txt', name: 'old', extension: '.txt', newName: 'new', status: 'ready' },
    ]
    const cmd = generateRenameCommands(entries, 'windows-ps')
    expect(cmd).toContain('Rename-Item')
    expect(cmd).toContain('old.txt')
    expect(cmd).toContain('new.txt')
  })

  it('macOS/Linux 生成 mv 命令', () => {
    const entries: FileEntry[] = [
      { originalName: 'old.txt', name: 'old', extension: '.txt', newName: 'new', status: 'ready' },
    ]
    const cmd = generateRenameCommands(entries, 'linux')
    expect(cmd).toContain('mv')
    expect(cmd).toContain('"old.txt"')
    expect(cmd).toContain('"new.txt"')
  })

  it('跳过没有新文件名的条目', () => {
    const entries: FileEntry[] = [
      { originalName: 'a.txt', name: 'a', extension: '.txt', newName: null, status: 'ready' },
      { originalName: 'b.txt', name: 'b', extension: '.txt', newName: 'new_b', status: 'ready' },
    ]
    const cmd = generateRenameCommands(entries, 'linux')
    expect(cmd).toContain('new_b')
    expect(cmd).not.toContain('a.txt')
  })

  it('跳过被标记为 skipped 的条目', () => {
    const entries: FileEntry[] = [
      { originalName: 'a.txt', name: 'a', extension: '.txt', newName: 'new_a', status: 'skipped' },
    ]
    const cmd = generateRenameCommands(entries, 'linux')
    expect(cmd).toContain('没有可重命名的文件')
  })
})

describe('generateRollbackCommands', () => {
  it('生成与原命令顺序相反的回滚命令', () => {
    const entries: FileEntry[] = [
      { originalName: 'old.txt', name: 'old', extension: '.txt', newName: 'new', status: 'ready' },
    ]
    const cmd = generateRollbackCommands(entries, 'linux')
    expect(cmd).toContain('mv')
    expect(cmd).toContain('"new.txt"')
    expect(cmd).toContain('"old.txt"')
  })
})
