/**
 * 输出与文件系统适配。
 *
 * 所有命令先产出结构化结果，再决定以 JSON 或人类可读文本打印；
 * 文件系统操作只在这里做，便于测试与替换。
 */

import fs from 'node:fs'
import path from 'node:path'
import { naturalSortBy } from '../../src/lib/naturalSort'
import type { RenamePair, RenameReport } from '../../src/lib/types'
import type { CliResult, RunOptions } from './types'

export interface ListDirResult {
  folder: string
  files: { name: string; size: number }[]
}

/** 列出目录下的普通文件（不递归、跳过隐藏文件与子目录）。 */
export function listDirectory(folder: string): ListDirResult {
  const resolved = path.resolve(folder)
  if (!fs.existsSync(resolved)) throw new Error(`文件夹不存在：${resolved}`)
  if (!fs.statSync(resolved).isDirectory()) throw new Error(`不是文件夹：${resolved}`)
  const entries = fs
    .readdirSync(resolved, { withFileTypes: true })
    .filter((entry) => entry.isFile() && !entry.name.startsWith('.'))
    .map((entry) => {
      const full = path.join(resolved, entry.name)
      return { name: entry.name, size: fs.statSync(full).size }
    })
  return { folder: resolved, files: naturalSortBy(entries, (entry) => entry.name) }
}

export function readTextFile(filePath: string): string {
  const resolved = path.resolve(filePath)
  if (!fs.existsSync(resolved)) throw new Error(`文件不存在：${resolved}`)
  return fs.readFileSync(resolved, 'utf8')
}

/** 读取文件为 ArrayBuffer，交给 lib/xlsx 的 parseXlsxArrayBuffer。 */
export function readFileAsArrayBuffer(filePath: string): ArrayBuffer {
  const resolved = path.resolve(filePath)
  if (!fs.existsSync(resolved)) throw new Error(`文件不存在：${resolved}`)
  const buffer = fs.readFileSync(resolved)
  return buffer.buffer.slice(buffer.byteOffset, buffer.byteOffset + buffer.byteLength) as ArrayBuffer
}

/**
 * 两阶段重命名：先全部改到临时名，再改到目标名。
 * 避免「A→B、B→A」互换，以及 Windows 大小写不敏感下的撞名。
 */
export function renameFilesInFolder(folder: string, pairs: readonly RenamePair[]): RenameReport {
  const resolved = path.resolve(folder)
  const failures: RenameReport['failures'] = []
  let renamed = 0

  if (pairs.length === 0) return { renamed: 0, failures: [] }

  // 阶段一：原文件 → 临时名
  const tempNames = new Map<string, string>()
  const stamp = Date.now().toString(36)
  pairs.forEach((pair, index) => {
    const from = path.join(resolved, pair.from)
    const temp = path.join(resolved, `.fmn-tmp-${stamp}-${index}-${path.extname(pair.from)}`)
    try {
      if (!fs.existsSync(from)) {
        failures.push({ from: pair.from, to: pair.to, reason: '源文件不存在' })
        return
      }
      fs.renameSync(from, temp)
      tempNames.set(pair.from, temp)
    } catch (error) {
      failures.push({ from: pair.from, to: pair.to, reason: error instanceof Error ? error.message : String(error) })
    }
  })

  // 阶段二：临时名 → 目标名
  for (const pair of pairs) {
    const temp = tempNames.get(pair.from)
    if (!temp) continue
    const to = path.join(resolved, pair.to)
    try {
      fs.renameSync(temp, to)
      renamed += 1
    } catch (error) {
      // 回滚到原名的机会：把临时名改回去
      const original = path.join(resolved, pair.from)
      try {
        fs.renameSync(temp, original)
      } catch {
        // 回滚也失败时保留临时名，避免文件丢失
      }
      failures.push({ from: pair.from, to: pair.to, reason: error instanceof Error ? error.message : String(error) })
    }
  }

  return { renamed, failures }
}

/** 写 manifest，返回落盘路径。 */
export function writeManifest(folder: string, pairs: readonly RenamePair[], report: RenameReport): string {
  const manifestPath = path.join(path.resolve(folder), 'rename-manifest.json')
  const manifest = {
    createdAt: new Date().toISOString(),
    pairs,
    report,
  }
  fs.writeFileSync(manifestPath, JSON.stringify(manifest, null, 2), 'utf8')
  return manifestPath
}

/** 统一打印。JSON 模式输出 { ok, data?, error? }，否则走 formatter。 */
export function printResult<T>(opts: RunOptions, result: CliResult<T>, format: (data: T) => string): void {
  if (opts.json) {
    process.stdout.write(JSON.stringify(result, null, 2) + '\n')
    return
  }
  if (!result.ok) {
    process.stderr.write(`fmn: ${result.error ?? '未知错误'}\n`)
    return
  }
  const text = format(result.data as T)
  if (text !== '') process.stdout.write(text + '\n')
}

export function fail(opts: RunOptions, error: string): never {
  if (opts.json) {
    process.stdout.write(JSON.stringify({ ok: false, error }, null, 2) + '\n')
    process.exit(1)
  }
  process.stderr.write(`fmn: ${error}\n`)
  process.exit(1)
}
