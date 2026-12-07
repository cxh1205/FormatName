/**
 * 架构边界检查。
 *
 * 硬约束（见 AGENTS.md §1）：
 * 1. src/components/** 与 src/composables/** 只允许 import src/engine/**、src/i18n/**、src/lib/ui/**；
 *    禁止 @tauri-apps/*、@formatname/core-ts、src/lib 的非 ui 部分。
 * 2. src/engine/desktop/** 是唯一允许 import @tauri-apps/* 的目录。
 * 3. packages/core-ts/** 是纯逻辑：不得 import 平台 API，不得依赖 DOM。
 * 4. crates/core 不允许出现 cfg(target_os)（在 Phase 1 之后启用）。
 *
 * 用法：node scripts/check-boundaries.mjs [--warn] [--json]
 */

import { existsSync } from 'node:fs'
import { dirname, join, relative, resolve } from 'node:path'
import { finish, hasFlag, importSpecifiers, readText, stripComments, walkFiles } from './lib/common.mjs'

const argv = process.argv.slice(2)
const root = process.cwd()
const problems = []

const UI_DIRS = ['src/components', 'src/composables']
const ALLOWED_UI_PREFIXES = ['@/engine', '@/i18n', '@/lib/ui']

/**
 * 相对路径是否越界到 src/lib 的非 ui 部分。
 * src/ 内部互相引用（组件之间、composable 之间）是允许的。
 */
function reachesForbiddenLib(file, spec) {
  const resolved = resolve(dirname(file), spec).replace(/\\/g, '/')
  const relativeToSrc = resolved.includes('/src/') ? resolved.slice(resolved.indexOf('/src/') + 1) : ''
  if (!relativeToSrc.startsWith('lib/')) return false
  return !relativeToSrc.startsWith('lib/ui/')
}

function isAllowedInUi(spec) {
  if (spec.startsWith('@/')) return ALLOWED_UI_PREFIXES.some((prefix) => spec.startsWith(prefix))
  return true // 相对路径另行判断，第三方包由人工判断
}

for (const dir of UI_DIRS) {
  const full = join(root, dir)
  if (!existsSync(full)) continue
  for (const file of walkFiles(full, { extensions: ['.ts', '.vue', '.tsx'] })) {
    const text = stripComments(readText(file) || '')
    for (const spec of importSpecifiers(text)) {
      const rel = relative(root, file).replace(/\\/g, '/')
      if (spec.startsWith('@tauri-apps/')) {
        problems.push(`${rel} 不得直接 import 平台包（${spec}），请走 src/engine/desktop`)
      } else if (spec.startsWith('@formatname/core-ts')) {
        problems.push(`${rel} 不得直接 import 领域实现（${spec}），请走 src/engine`)
      } else if (spec.includes('lib/pluginHost') || spec.includes('lib/keywordStrategy')) {
        problems.push(`${rel} 不得 import 已废弃的插件/策略注册表（${spec}）`)
      } else if (!isAllowedInUi(spec) || reachesForbiddenLib(file, spec)) {
        problems.push(`${rel} 的 import 不在允许清单内：${spec}`)
      }
    }
  }
}

// @tauri-apps 只允许出现在 src/engine/desktop
for (const file of walkFiles(join(root, 'src'), { extensions: ['.ts', '.vue', '.tsx'] })) {
  const rel = relative(root, file).replace(/\\/g, '/')
  if (rel.startsWith('src/engine/desktop/')) continue
  const text = stripComments(readText(file) || '')
  for (const spec of importSpecifiers(text)) {
    if (spec.startsWith('@tauri-apps/')) {
      problems.push(`${rel} 不得 import 平台包（${spec}），只有 src/engine/desktop/** 可以`)
    }
  }
}

// packages/core-ts 是纯逻辑（测试目录允许读夹具文件）
const coreTs = join(root, 'packages', 'core-ts')
if (existsSync(coreTs)) {
  for (const file of walkFiles(coreTs, { extensions: ['.ts', '.tsx'] })) {
    const rel = relative(root, file).replace(/\\/g, '/')
    if (rel.includes('/__tests__/')) continue
    const raw = readText(file) || ''
    const text = stripComments(raw)
    for (const spec of importSpecifiers(text)) {
      if (spec.startsWith('@tauri-apps/') || spec.startsWith('node:') || spec.startsWith('fs') || spec.startsWith('path')) {
        problems.push(`${rel} 是纯逻辑包，不得依赖平台 API（${spec}）`)
      }
      if (spec.startsWith('@/') || /^\.\.\/\.\.\/src/.test(spec)) {
        problems.push(`${rel} 是纯逻辑包，不得 import 前端代码（${spec}）`)
      }
    }
    for (const forbidden of ['document.', 'window.', 'localStorage', 'navigator.', 'DOMParser']) {
      if (text.includes(forbidden)) problems.push(`${rel} 是纯逻辑包，不得触碰浏览器 API（${forbidden}）`)
    }
  }
}

// crates/core 不允许出现 cfg(target_os)（只检查 src/，测试允许读夹具文件）
const cratesCoreSrc = join(root, 'crates', 'core', 'src')
if (existsSync(cratesCoreSrc)) {
  for (const file of walkFiles(cratesCoreSrc, { extensions: ['.rs'] })) {
    const rel = relative(root, file).replace(/\\/g, '/')
    const text = readText(file) || ''
    if (/cfg\s*\(\s*target_os/.test(text)) {
      problems.push(`${rel} 属于 crates/core，不允许出现 cfg(target_os)（平台差异请放 crates/platform）`)
    }
    if (/std::fs|use\s+std::fs|File::open|fs::write|fs::read/.test(text)) {
      problems.push(`${rel} 属于 crates/core，不允许做文件 IO（请放 crates/platform）`)
    }
  }
}

finish('check-boundaries', problems, { warn: hasFlag(argv, '--warn'), json: hasFlag(argv, '--json') })
