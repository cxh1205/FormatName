import fs from 'node:fs'
import os from 'node:os'
import path from 'node:path'
import { afterEach, describe, expect, it } from 'vitest'
import { listDirectory, renameFilesInFolder, writeManifest } from '../io'

const cleanup: string[] = []

function tempDir(): string {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'fmn-io-'))
  cleanup.push(dir)
  return dir
}

afterEach(() => {
  while (cleanup.length > 0) fs.rmSync(cleanup.pop() as string, { recursive: true, force: true })
})

describe('listDirectory', () => {
  it('列出普通文件并跳过隐藏文件与子目录', () => {
    const dir = tempDir()
    fs.writeFileSync(path.join(dir, 'b.txt'), 'b')
    fs.writeFileSync(path.join(dir, 'a.txt'), 'a')
    fs.writeFileSync(path.join(dir, '.hidden'), 'h')
    fs.mkdirSync(path.join(dir, 'sub'))
    const result = listDirectory(dir)
    expect(result.files.map((file) => file.name)).toEqual(['a.txt', 'b.txt'])
  })
})

describe('renameFilesInFolder', () => {
  it('两阶段改名能完成互换（a↔b）', () => {
    const dir = tempDir()
    fs.writeFileSync(path.join(dir, 'a.txt'), 'A')
    fs.writeFileSync(path.join(dir, 'b.txt'), 'B')
    const report = renameFilesInFolder(dir, [
      { from: 'a.txt', to: 'b.txt' },
      { from: 'b.txt', to: 'a.txt' },
    ])
    expect(report.renamed).toBe(2)
    expect(fs.readFileSync(path.join(dir, 'b.txt'), 'utf8')).toBe('A')
    expect(fs.readFileSync(path.join(dir, 'a.txt'), 'utf8')).toBe('B')
  })

  it('源文件缺失记为失败', () => {
    const dir = tempDir()
    fs.writeFileSync(path.join(dir, 'a.txt'), 'A')
    const report = renameFilesInFolder(dir, [{ from: 'missing.txt', to: 'x.txt' }])
    expect(report.renamed).toBe(0)
    expect(report.failures[0].code).toBe('SOURCE_NOT_FOUND')
  })
})

describe('writeManifest', () => {
  it('写入 rename-manifest.json 并返回路径', () => {
    const dir = tempDir()
    const report = { renamed: 1, failures: [] }
    const manifestPath = writeManifest(dir, [{ from: 'a.txt', to: 'b.txt' }], report)
    expect(manifestPath).toBe(path.join(dir, 'rename-manifest.json'))
    expect(JSON.parse(fs.readFileSync(manifestPath, 'utf8')).report.renamed).toBe(1)
  })
})
