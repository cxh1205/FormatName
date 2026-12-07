/**
 * skill 规范检查（与 fmn skill doctor 同一套规则，不依赖 fmn 二进制）。
 *
 * 规则见 AGENTS.md §7 与 upgrade/UPGRADE-MANUAL.md §8：
 * - frontmatter 只允许 name / description / license / metadata / allowed-tools；
 * - name 必须等于目录名；
 * - description 单行、≤1024 字符、英文；
 * - 正文出现的每条 fmn 命令都必须真实存在（以 spec/cli-commands.json 为准）。
 *
 * 用法：node scripts/check-skill.mjs [--warn] [--json]
 */

import { existsSync, readdirSync } from 'node:fs'
import { join } from 'node:path'
import { finish, hasFlag, readJson, readText } from './lib/common.mjs'

const argv = process.argv.slice(2)
const root = process.cwd()
const problems = []

const skillDir = join(root, 'skills', 'fmn')
const skillPath = join(skillDir, 'SKILL.md')
if (!existsSync(skillPath)) {
  console.log('[check-skill] skills/fmn/SKILL.md 不存在')
  process.exit(1)
}

const text = readText(skillPath) || ''
const frontmatterMatch = /^---\r?\n([\s\S]*?)\r?\n---/.exec(text)
if (!frontmatterMatch) {
  problems.push('SKILL.md 缺少 YAML frontmatter')
} else {
  const body = frontmatterMatch[1]
  const entries = []
  let currentKey = null
  for (const line of body.split(/\r?\n/)) {
    const match = /^([A-Za-z0-9_-]+):\s*(.*)$/.exec(line)
    if (match) {
      currentKey = match[1]
      entries.push({ key: currentKey, value: match[2].trim(), indent: 0 })
      continue
    }
    if (/^\s+\S/.test(line) && currentKey) {
      entries.push({ key: currentKey, value: `${entries[entries.length - 1].value} ${line.trim()}`.trim(), indent: 1 })
      continue
    }
    currentKey = null
  }
  const topLevel = entries.filter((entry) => entry.indent === 0)
  const allowed = new Set(['name', 'description', 'license', 'metadata', 'allowed-tools'])
  for (const entry of topLevel) {
    if (!allowed.has(entry.key)) problems.push(`frontmatter 含不允许的键「${entry.key}」（只允许 ${[...allowed].join(' / ')}）`)
  }
  const nameEntry = topLevel.find((entry) => entry.key === 'name')
  if (!nameEntry) problems.push('frontmatter 缺少 name')
  else if (nameEntry.value !== 'fmn') problems.push(`name 必须等于目录名 fmn，当前为「${nameEntry.value}」`)

  const descriptionEntry = topLevel.find((entry) => entry.key === 'description')
  if (!descriptionEntry) problems.push('frontmatter 缺少 description')
  else {
    const description = descriptionEntry.value
    if (description.length === 0) problems.push('description 不能为空')
    if (description.length > 1024) problems.push(`description 长度 ${description.length} 超过 1024`)
    if (/[一-鿿]/.test(description)) problems.push('description 必须是英文')
  }

  const metaVersion = /^\s*version:\s*(\S+)\s*$/m.exec(body)
  const pkg = readJson(join(root, 'package.json'))
  if (pkg && pkg.version) {
    if (!metaVersion) problems.push('frontmatter metadata 缺少 version')
    else if (metaVersion[1] !== pkg.version) problems.push(`metadata.version 为 ${metaVersion[1]}，应为 ${pkg.version}`)
  }
}

// references 目录：必须存在、必须被 SKILL.md 引用
const referencesDir = join(skillDir, 'references')
const referenceFiles = existsSync(referencesDir)
  ? readdirSync(referencesDir).filter((name) => name.endsWith('.md'))
  : []
if (referenceFiles.length === 0) problems.push('skills/fmn/references 下没有 .md 文件')
for (const name of referenceFiles) {
  if (!text.includes(`references/${name}`)) problems.push(`SKILL.md 没有引用 references/${name}`)
}
for (const match of text.matchAll(/references\/([A-Za-z0-9._-]+\.md)/g)) {
  if (!existsSync(join(referencesDir, match[1]))) problems.push(`SKILL.md 引用了不存在的 references/${match[1]}`)
}

// 正文里出现的 fmn 命令必须真实存在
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

const bodies = [frontmatterMatch ? text.slice(frontmatterMatch[0].length) : text]
for (const name of referenceFiles) bodies.push(readText(join(referencesDir, name)) || '')
for (const body of bodies) {
  const stripped = body.replace(/```[\s\S]*?```/g, ' ').replace(/`[^`]*`/g, ' ')
  for (const match of stripped.matchAll(/\bfmn\s+(--?[a-z][a-z-]*|[a-z][a-z0-9-]*)/g)) {
    const command = match[1]
    if (command.startsWith('-')) continue
    if (!known.has(command)) problems.push(`正文出现不存在的命令「fmn ${command}」`)
  }
}

finish('check-skill', problems, { warn: hasFlag(argv, '--warn'), json: hasFlag(argv, '--json') })
