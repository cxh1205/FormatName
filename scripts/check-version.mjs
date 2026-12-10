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
 * 另外检查「不许硬编码版本号」：界面与 HTML 里只能出现占位符
 * （前端 `__APP_VERSION__`、HTML 的 `%APP_VERSION%`），否则界面上的版本会与发布版本脱节。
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

// spec/release-assets.json 的顶层 version（产物清单里的版本副本，测试会断言它）
const releaseSpecPath = join(root, 'spec', 'release-assets.json')
if (existsSync(releaseSpecPath)) {
  const releaseSpec = readJson(releaseSpecPath)
  check('spec/release-assets.json', releaseSpec && releaseSpec.version)
}

// spec/cli-commands.json 的顶层 version（命令面清单里的版本副本）
const cliSpecPath = join(root, 'spec', 'cli-commands.json')
if (existsSync(cliSpecPath)) {
  const cliSpec = readJson(cliSpecPath)
  check('spec/cli-commands.json', cliSpec && cliSpec.version)
}

/* ---------- 不许硬编码版本号 ---------- */

/**
 * 收集会被用户看到的源文件（组件模板与样式）。
 *
 * 只看 `.vue` 与 `.html`：`src/i18n/*.ts` 的注释里会出现历史版本号（例如「3.0.1 起」），
 * 那是事实陈述，不是「界面上显示的版本」，不该被拦。
 */
function visibleSourceFiles(dir) {
  const files = []
  if (!existsSync(dir)) return files
  for (const entry of readdirSync(dir, { withFileTypes: true })) {
    const path = join(dir, entry.name)
    if (entry.isDirectory()) {
      if (entry.name === '__tests__' || entry.name === 'node_modules') continue
      files.push(...visibleSourceFiles(path))
      continue
    }
    if (!/\.vue$/.test(entry.name)) continue
    files.push(path)
  }
  return files
}

/** 文件里出现了写死的版本号（形如 3.1.2）。 */
function hardcodedVersion(text) {
  const matched = /\b\d+\.\d+\.\d+\b/.exec(text)
  return matched ? matched[0] : null
}

const htmlPath = join(root, 'index.html')
if (existsSync(htmlPath)) {
  const text = readText(htmlPath) || ''
  if (!text.includes('%APP_VERSION%')) {
    problems.push('index.html 缺少 %APP_VERSION% 占位符（版本应由构建注入）')
  }
  const hardcoded = hardcodedVersion(text)
  if (hardcoded) problems.push(`index.html 硬编码了版本号 ${hardcoded}`)
}

for (const file of visibleSourceFiles(join(root, 'src'))) {
  const text = readText(file) || ''
  const hardcoded = hardcodedVersion(text)
  if (hardcoded) {
    problems.push(`${file.replace(root + '\\', '').replace(root + '/', '')} 硬编码了版本号 ${hardcoded}`)
  }
}

finish('check-version', problems, { warn: hasFlag(argv, '--warn'), json: hasFlag(argv, '--json') })
