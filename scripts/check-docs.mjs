/**
 * 文档一致性检查。
 *
 * - README×3 里出现的每条 `fmn <命令>` 都必须真实存在（以 spec/cli-commands.json 为准）；
 * - README 下载表里的产物名必须与 spec/release-assets.json 一致；
 * - docs/CHANGELOG.md 必须有当前版本的条目；
 * - 仓库里不得再出现已废弃的术语与脚本名。
 *
 * 用法：node scripts/check-docs.mjs [--warn] [--json] [--no-terminology]
 */

import { existsSync } from 'node:fs'
import { join } from 'node:path'
import { finish, hasFlag, readJson, readText, walkFiles } from './lib/common.mjs'

const argv = process.argv.slice(2)
const root = process.cwd()
const problems = []

const pkg = readJson(join(root, 'package.json'))
const version = pkg && typeof pkg.version === 'string' ? pkg.version : null

const cliSpec = readJson(join(root, 'spec', 'cli-commands.json'))
const known = new Set(['help'])
if (cliSpec && Array.isArray(cliSpec.commands)) {
  for (const command of cliSpec.commands) {
    known.add(command.name)
    for (const sub of command.subcommands || []) known.add(`${command.name} ${sub}`)
  }
} else {
  problems.push('缺少 spec/cli-commands.json，无法校验命令名')
}

const readmes = ['README.md', 'README.en-US.md', 'README.zh-TW.md']
const readmeTexts = new Map()
for (const name of readmes) {
  const path = join(root, name)
  if (!existsSync(path)) {
    problems.push(`缺少 ${name}`)
    continue
  }
  readmeTexts.set(name, readText(path) || '')
}

for (const [name, text] of readmeTexts) {
  // 正文里的 `fmn xxx` 与代码块里的 `fmn xxx` 都要校验：
  // 代码块最容易写出根本不存在的命令（曾经就写过 `fmn e2e`）。
  const prose = text.replace(/```[\s\S]*?```/g, ' ').replace(/`[^`]*`/g, ' ')
  const blocks = [...text.matchAll(/```[\s\S]*?```/g)].map((match) => match[0])
  const sources = [prose, ...blocks]
  for (const source of sources) {
    for (const match of source.matchAll(/\bfmn\s+(--?[a-z][a-z-]*|[a-z][a-z0-9-]*)/g)) {
      const command = match[1]
      if (command.startsWith('-')) continue
      if (!known.has(command)) problems.push(`${name} 出现不存在的命令「fmn ${command}」`)
    }
  }
}

// 产物名必须与 spec/release-assets.json 一致
const assets = readJson(join(root, 'spec', 'release-assets.json'))
if (!assets || !Array.isArray(assets.assets)) {
  problems.push('缺少 spec/release-assets.json，无法校验产物名')
} else {
  const rendered = new Set()
  const push = (template) => {
    if (typeof template === 'string') rendered.add(template.replace(/\{version\}/g, version || '{version}'))
  }
  push(assets.web && assets.web.file)
  for (const asset of assets.assets) push(asset.file)
  for (const [name, text] of readmeTexts) {
    const tokens = new Set()
    for (const match of text.matchAll(/FormatName[_-][0-9][^\s)"|]*\.(?:exe|dmg|zip|deb|AppImage|tar\.gz)/g)) tokens.add(match[0])
    for (const match of text.matchAll(/fmn-[0-9][^\s)"|]*/g)) tokens.add(match[0])
    for (const token of tokens) {
      if (!rendered.has(token)) problems.push(`${name} 里的产物名「${token}」不在 spec/release-assets.json 中`)
    }
  }
}

// CHANGELOG 必须有当前版本条目
const changelogPath = join(root, 'docs', 'CHANGELOG.md')
if (!existsSync(changelogPath)) {
  problems.push('缺少 docs/CHANGELOG.md')
} else if (version) {
  const text = readText(changelogPath) || ''
  if (!text.includes(version)) problems.push(`docs/CHANGELOG.md 里没有 ${version} 的条目`)
}

// 废弃术语与脚本名（只扫代码与配置，历史文档不在范围内）
if (!hasFlag(argv, '--no-terminology')) {
  const banned = ['availableInV3', 'WORKFLOW_VERSION', 'cli/dist', 'build:cli', 'typecheck:cli']
  const self = join(root, 'scripts', 'check-docs.mjs')
  const scanned = [
    ...walkFiles(join(root, 'src'), { extensions: ['.ts', '.vue', '.json'] }),
    ...walkFiles(join(root, 'packages'), { extensions: ['.ts', '.json'] }),
    ...walkFiles(join(root, 'crates'), { extensions: ['.rs', '.toml'] }),
    ...walkFiles(join(root, 'src-tauri'), { extensions: ['.rs', '.toml', '.json'] }),
    ...walkFiles(join(root, 'scripts'), { extensions: ['.mjs'] }),
    join(root, 'package.json'),
    join(root, 'pnpm-workspace.yaml'),
    join(root, 'vitest.config.ts'),
    join(root, '.gitignore'),
  ].filter((file) => existsSync(file) && file !== self)
  for (const file of scanned) {
    const text = readText(file) || ''
    for (const word of banned) {
      if (text.includes(word)) problems.push(`${file.replace(root + '\\', '').replace(root + '/', '')} 里仍有已废弃的「${word}」`)
    }
  }
}

finish('check-docs', problems, { warn: hasFlag(argv, '--warn'), json: hasFlag(argv, '--json') })
