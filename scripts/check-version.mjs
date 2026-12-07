/**
 * 版本一致性检查。
 *
 * 版本唯一来源 = package.json.version。以下位置的版本必须与之一致：
 * - src-tauri/tauri.conf.json
 * - 根 Cargo.toml 的 [workspace.package].version
 * - 已存在的 crates 下各 crate 的 Cargo.toml、src-tauri/Cargo.toml
 * - packages 下各包的 package.json
 * - skills/fmn/SKILL.md frontmatter 的 metadata.version
 *
 * 用法：node scripts/check-version.mjs [--warn] [--json]
 */

import { existsSync } from 'node:fs'
import { readdirSync } from 'node:fs'
import { join } from 'node:path'
import { finish, hasFlag, readJson, readText } from './lib/common.mjs'

const argv = process.argv.slice(2)
const root = process.cwd()
const problems = []

const pkg = readJson(join(root, 'package.json'))
if (!pkg || typeof pkg.version !== 'string') {
  console.log('[check-version] 无法读取 package.json.version')
  process.exit(1)
}
const version = pkg.version
console.log(`[check-version] 版本唯一来源 package.json.version = ${version}`)

/** 从 Cargo.toml 里取 [package] 或 [workspace.package] 的 version。 */
function cargoVersion(text) {
  const lines = text.split(/\r?\n/)
  let section = ''
  for (const line of lines) {
    const trimmed = line.trim()
    if (trimmed.startsWith('[')) {
      section = trimmed
      continue
    }
    const match = /^version\s*=\s*"([^"]+)"/.exec(trimmed)
    if (match && (section === '[package]' || section === '[workspace.package]')) return match[1]
    // `version.workspace = true` 表示继承 workspace 的版本。
    if (/^version\.workspace\s*=\s*true/.test(trimmed) && section === '[package]') return 'workspace'
  }
  return null
}

function check(label, value) {
  if (value === null || value === undefined) {
    problems.push(`${label} 缺少版本号`)
    return
  }
  // 继承 workspace 的版本视为一致（具体值由 workspace 决定）。
  if (value === 'workspace') {
    console.log(`  - ${label} = workspace（继承 ${version}）✓`)
    return
  }
  if (value !== version) problems.push(`${label} 版本为 ${value}，应为 ${version}`)
  else console.log(`  - ${label} = ${value} ✓`)
}

// tauri.conf.json
const tauriPath = join(root, 'src-tauri', 'tauri.conf.json')
if (existsSync(tauriPath)) {
  const tauri = readJson(tauriPath)
  check('src-tauri/tauri.conf.json', tauri && tauri.version)
}

// 根 Cargo.toml
const rootCargo = join(root, 'Cargo.toml')
if (existsSync(rootCargo)) {
  const text = readText(rootCargo) || ''
  const value = cargoVersion(text)
  if (value === null) problems.push('Cargo.toml 缺少 [workspace.package].version')
  else check('Cargo.toml [workspace.package]', value)
}

// crates/*
const cratesDir = join(root, 'crates')
if (existsSync(cratesDir)) {
  for (const entry of readdirSync(cratesDir, { withFileTypes: true })) {
    if (!entry.isDirectory()) continue
    const manifest = join(cratesDir, entry.name, 'Cargo.toml')
    if (!existsSync(manifest)) continue
    const value = cargoVersion(readText(manifest) || '')
    check(`crates/${entry.name}/Cargo.toml`, value)
  }
}

// src-tauri/Cargo.toml
const tauriCargo = join(root, 'src-tauri', 'Cargo.toml')
if (existsSync(tauriCargo)) {
  const value = cargoVersion(readText(tauriCargo) || '')
  check('src-tauri/Cargo.toml', value)
}

// packages/*/package.json
const packagesDir = join(root, 'packages')
if (existsSync(packagesDir)) {
  for (const entry of readdirSync(packagesDir, { withFileTypes: true })) {
    if (!entry.isDirectory()) continue
    const manifest = join(packagesDir, entry.name, 'package.json')
    if (!existsSync(manifest)) continue
    const value = readJson(manifest)
    check(`packages/${entry.name}/package.json`, value && value.version)
  }
}

// skills/fmn/SKILL.md 的 metadata.version
const skillPath = join(root, 'skills', 'fmn', 'SKILL.md')
if (existsSync(skillPath)) {
  const text = readText(skillPath) || ''
  const match = /^\s*version:\s*(\S+)\s*$/m.exec(text)
  check('skills/fmn/SKILL.md metadata.version', match ? match[1] : null)
}

finish('check-version', problems, { warn: hasFlag(argv, '--warn'), json: hasFlag(argv, '--json') })
