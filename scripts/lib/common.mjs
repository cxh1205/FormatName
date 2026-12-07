/**
 * 仓库脚本共用的小工具。
 *
 * 约定：
 * - 每个检查脚本默认「发现问题即失败（退出码 1）」；
 * - 传 `--warn` 时只报告不拦截（退出码 0），用于迁移期；
 * - 传 `--json` 时输出机器可读结果。
 */

import { existsSync, readFileSync, readdirSync } from 'node:fs'
import { extname, join } from 'node:path'

const SKIP_DIRS = new Set(['node_modules', 'target', 'dist', 'dist-ssr', '.git', 'artifacts', 'node_modules_cache'])

export function hasFlag(argv, name) {
  return argv.includes(name)
}

export function flagValue(argv, name) {
  const index = argv.indexOf(name)
  return index >= 0 && index + 1 < argv.length ? argv[index + 1] : undefined
}

export function readText(path) {
  try {
    return readFileSync(path, 'utf8')
  } catch {
    return null
  }
}

export function readJson(path) {
  const text = readText(path)
  if (text === null) return null
  try {
    return JSON.parse(text)
  } catch (error) {
    return { __parseError: `${path}: ${error.message}` }
  }
}

/** 递归列出目录下的文件（跳过构建产物目录）。 */
export function walkFiles(dir, { extensions } = {}) {
  const out = []
  if (!existsSync(dir)) return out
  const stack = [dir]
  while (stack.length > 0) {
    const current = stack.pop()
    let entries = []
    try {
      entries = readdirSync(current, { withFileTypes: true })
    } catch {
      continue
    }
    for (const entry of entries) {
      const full = join(current, entry.name)
      if (entry.isDirectory()) {
        if (SKIP_DIRS.has(entry.name)) continue
        stack.push(full)
      } else if (!extensions || extensions.includes(extname(entry.name))) {
        out.push(full)
      }
    }
  }
  return out
}

/** 去掉注释，避免把说明文字里的关键字当成代码。 */
export function stripComments(text) {
  return text
    .replace(/\/\*[\s\S]*?\*\//g, ' ')
    .replace(/(^|[^:])\/\/.*$/gm, '$1')
}

/** 取出文件里所有 import/export 的模块说明符。 */
export function importSpecifiers(text) {
  const specs = []
  const patterns = [
    /\bfrom\s+['"]([^'"]+)['"]/g,
    /\bimport\s+['"]([^'"]+)['"]/g,
    /\bimport\(\s*['"]([^'"]+)['"]\s*\)/g,
    /\brequire\(\s*['"]([^'"]+)['"]\s*\)/g,
  ]
  for (const pattern of patterns) {
    let match
    while ((match = pattern.exec(text)) !== null) specs.push(match[1])
  }
  return specs
}

/** 统一的收尾输出与退出码。 */
export function finish(name, problems, { warn = false, json = false } = {}) {
  const failed = problems.length > 0
  if (json) {
    console.log(JSON.stringify({ check: name, ok: !failed, warn, problems }, null, 2))
  } else if (failed) {
    console.log(`[${name}] 发现 ${problems.length} 个问题${warn ? '（--warn 仅报告，不拦截）' : ''}：`)
    for (const problem of problems) console.log(`  - ${problem}`)
  } else {
    console.log(`[${name}] 通过`)
  }
  process.exit(failed && !warn ? 1 : 0)
}
