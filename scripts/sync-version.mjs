/**
 * 版本同步脚本。
 *
 * 版本唯一来源 = `package.json.version`。本脚本把其它地方的版本对齐到它：
 * - `src-tauri/tauri.conf.json` 的 `version`；
 * - 根 `Cargo.toml` 的 `[workspace.package].version`；
 * - `src-tauri/Cargo.toml` 的 `[package].version`；
 * - packages 下各包的 package.json 的 `version`；
 * - `skills/fmn/SKILL.md` frontmatter 的 `metadata.version`。
 *
 * 只改版本号，不动文件里的其它内容（`tauri.conf.json` 里维护者未提交的改动会被保留）。
 *
 * 用法：node scripts/sync-version.mjs [--check]
 */

import { existsSync, readFileSync, readdirSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'

const root = process.cwd()
const check = process.argv.includes('--check')

const pkg = JSON.parse(readFileSync(join(root, 'package.json'), 'utf8'))
const version = pkg.version
const problems = []

function patch(path, apply) {
  if (!existsSync(path)) return
  const before = readFileSync(path, 'utf8')
  const after = apply(before)
  if (after === before) return
  if (check) {
    problems.push(`${path} 的版本与 package.json（${version}）不一致`)
    return
  }
  writeFileSync(path, after, 'utf8')
  console.log(`  ✓ ${path.replace(root + '\\', '').replace(root + '/', '')} → ${version}`)
}

// src-tauri/tauri.conf.json：只改 version 字段。
patch(join(root, 'src-tauri', 'tauri.conf.json'), (text) =>
  text.replace(/("version"\s*:\s*)"[^"]*"/, `$1"${version}"`),
)

// 根 Cargo.toml 的 [workspace.package]。
patch(join(root, 'Cargo.toml'), (text) => {
  const lines = text.split(/\r?\n/)
  let inWorkspacePackage = false
  return lines
    .map((line) => {
      if (line.trim().startsWith('[')) inWorkspacePackage = line.trim() === '[workspace.package]'
      if (inWorkspacePackage && /^version\s*=/.test(line.trim())) {
        return line.replace(/version\s*=\s*"[^"]*"/, `version = "${version}"`)
      }
      return line
    })
    .join('\n')
})

// src-tauri/Cargo.toml 的 [package].version。
patch(join(root, 'src-tauri', 'Cargo.toml'), (text) => {
  const lines = text.split(/\r?\n/)
  let inPackage = false
  return lines
    .map((line) => {
      if (line.trim().startsWith('[')) inPackage = line.trim() === '[package]'
      if (inPackage && /^version\s*=/.test(line.trim())) {
        return line.replace(/version\s*=\s*"[^"]*"/, `version = "${version}"`)
      }
      return line
    })
    .join('\n')
})

// packages/*/package.json。
const packagesDir = join(root, 'packages')
if (existsSync(packagesDir)) {
  for (const entry of readdirSync(packagesDir, { withFileTypes: true })) {
    if (!entry.isDirectory()) continue
    const path = join(packagesDir, entry.name, 'package.json')
    if (!existsSync(path)) continue
    patch(path, (text) => {
      const data = JSON.parse(text)
      data.version = version
      return `${JSON.stringify(data, null, 2)}\n`
    })
  }
}

// skills/fmn/SKILL.md 的 metadata.version。
patch(join(root, 'skills', 'fmn', 'SKILL.md'), (text) =>
  text.replace(/^(\s*version:\s*)\S+\s*$/m, `$1${version}`),
)

// spec/release-assets.json 顶层的 version：产物清单里也记了一份版本，
// 供 `scripts/__tests__` 断言它与 package.json 一致。只替换第一个 `"version": "…"`，
// 不会碰 `{version}` 占位符（那前面是 `{`，不是引号）。
patch(join(root, 'spec', 'release-assets.json'), (text) =>
  text.replace(/("version"\s*:\s*)"[^"]*"/, `$1"${version}"`),
)

// spec/cli-commands.json 顶层的 version：命令面清单同样记了一份版本。
patch(join(root, 'spec', 'cli-commands.json'), (text) =>
  text.replace(/("version"\s*:\s*)"[^"]*"/, `$1"${version}"`),
)

if (problems.length > 0) {
  console.error('[sync-version] 版本不一致：')
  for (const problem of problems) console.error(`  - ${problem}`)
  process.exit(1)
}
console.log(`[sync-version] 版本已统一为 ${version}`)
