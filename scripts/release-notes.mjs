/**
 * Release 正文生成（中文表 + 英文表）。
 *
 * 规则（AGENTS.md §11）：
 * - 产物名与文案全部来自 `spec/release-assets.json`（`label` / `note` 都是 zh-CN / en 两份）；
 * - 下载链接指向 GitHub Release：`https://github.com/<owner>/<repo>/releases/download/<tag>/<file>`；
 *   `owner/repo` 从 package.json 的 `repository` 读，读不到时用默认仓库兜底；
 * - 「本次更新要点」从 `docs/CHANGELOG.md` 的当前版本小节提取；小节不存在就整段省略，绝不编造。
 *
 * 用法：node scripts/release-notes.mjs [--version 3.1.1] [--tag v3.1.1] [--repo <owner/repo>] [--out <文件>]
 */

import { existsSync, writeFileSync } from 'node:fs'
import { join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import { flagValue, hasFlag, readJson, readText } from './lib/common.mjs'
import { expectedAssets, loadSpec, readVersion, repoRoot } from './release-assets.mjs'

/** 读不到 repository 时的兜底仓库。 */
export const DEFAULT_REPO = 'cxh1205/FormatName'

/** 更新日志的默认位置。 */
export const DEFAULT_CHANGELOG = join('docs', 'CHANGELOG.md')

/**
 * 从 package.json 的 `repository` 解析 `owner/repo`。
 *
 * 支持字符串（`owner/repo` 或 git 网址）与对象（`{ type, url }`）两种写法。
 */
export function resolveRepoSlug(pkg) {
  const repository = pkg && typeof pkg === 'object' ? pkg.repository : null
  let raw = null
  if (typeof repository === 'string') raw = repository
  else if (repository && typeof repository === 'object' && typeof repository.url === 'string') {
    raw = repository.url
  }
  if (raw) {
    const cleaned = raw.replace(/^git\+/, '').replace(/\.git$/, '').trim()
    const github = /github\.com[/:]([^/\s]+)\/([^/\s]+)/.exec(cleaned)
    if (github) return `${github[1]}/${github[2]}`
    const parts = cleaned.split(/[/:]/).filter(Boolean)
    if (parts.length >= 2) return `${parts[parts.length - 2]}/${parts[parts.length - 1]}`
  }
  return DEFAULT_REPO
}

/** Release 附件下载链接。 */
export function downloadUrl(repo, tag, file) {
  return `https://github.com/${repo}/releases/download/${tag}/${file}`
}

/**
 * 从更新日志里提取某个版本小节的要点。
 *
 * 返回 `null` 表示没有这个小节（调用方应整段省略）；否则返回条目数组，
 * 条目分两类：`heading`（小标题）与 `bullet`（要点）。
 */
export function extractChangelogHighlights(text, version) {
  if (typeof text !== 'string' || text.length === 0) return null
  const lines = text.split(/\r?\n/)
  let startIndex = -1
  let startLevel = 2
  for (let index = 0; index < lines.length; index += 1) {
    const match = /^(\#{1,6})\s+\[?v?([0-9][^\]\s]*)\]?/.exec(lines[index])
    if (match && match[2] === version) {
      startIndex = index
      startLevel = match[1].length
      break
    }
  }
  if (startIndex < 0) return null
  const items = []
  let current = null
  for (const line of lines.slice(startIndex + 1)) {
    const trimmed = line.trim()
    const sub = /^(\#{1,6})\s+(.*)$/.exec(trimmed)
    if (sub) {
      if (sub[1].length <= startLevel) break
      if (current) {
        items.push(current)
        current = null
      }
      items.push({ type: 'heading', text: sub[2].trim() })
      continue
    }
    const bullet = /^(\s*)[-*+]\s+(.*)$/.exec(line)
    if (bullet) {
      if (current) items.push(current)
      current = { type: 'bullet', indent: Math.floor(bullet[1].length / 2), text: bullet[2].trim() }
      continue
    }
    if (current && trimmed) {
      current.text = `${current.text} ${trimmed}`
    }
  }
  if (current) items.push(current)
  const bullets = items.filter((item) => item.type === 'bullet')
  if (bullets.length === 0) return null
  return items
}

/** 把要点渲染成 Markdown 列表。 */
export function renderHighlights(items) {
  const lines = []
  for (const item of items || []) {
    if (item.type === 'heading') {
      lines.push('', `**${item.text}**`, '')
      continue
    }
    lines.push(`${'  '.repeat(item.indent || 0)}- ${item.text}`)
  }
  return lines.join('\n').trim()
}

/** 生成一张下载表。行数据为 `{ label, note, file }`（文案已按语言取好）。 */
export function renderTable(rows, { repo, tag, headers }) {
  const lines = [`| ${headers.join(' | ')} |`, `| ${headers.map(() => '---').join(' | ')} |`]
  for (const row of rows) {
    const url = downloadUrl(repo, tag, row.file)
    lines.push(`| ${row.label} | [${row.file}](${url}) | ${row.note} |`)
  }
  return lines.join('\n')
}

/**
 * 生成 Release 正文（Markdown）。
 *
 * `buildReleaseNotes({ version, tag })` 是纯函数，可直接被测试调用。
 */
export function buildReleaseNotes({
  version,
  tag,
  spec,
  repo = DEFAULT_REPO,
  changelogText = null,
  productName = 'FormatName',
} = {}) {
  if (!spec) throw new Error('缺少产物清单 spec')
  const resolvedTag = tag || `v${version}`
  const assets = expectedAssets({ spec, version })
  const web = assets.find((asset) => asset.kind === 'web')
  const downloads = assets.filter((asset) => asset.kind !== 'web')

  // 网页版的备注在两种语言里各补一句「在线体验」，不要把中文串进英文表。
  const WEB_SITE_SUFFIX = {
    'zh-CN': (site) => `（在线体验：${site}）`,
    en: (site) => ` (live demo: ${site})`,
  }

  const webNote = (locale) => {
    const note = (web && web.note && web.note[locale]) || ''
    const site = web && web.url ? web.url : ''
    const suffix = WEB_SITE_SUFFIX[locale]
    return site && suffix ? `${note}${suffix(site)}` : note
  }

  const zhRows = [
    web
      ? {
        id: web.id,
        file: web.file,
        label: (web.label && web.label['zh-CN']) || web.file,
        note: webNote('zh-CN'),
      }
      : null,
    ...downloads.map((asset) => ({
      id: asset.id,
      file: asset.file,
      label: (asset.label && asset.label['zh-CN']) || asset.file,
      note: (asset.note && asset.note['zh-CN']) || '',
    })),
  ].filter(Boolean)

  const enRows = [
    web
      ? {
        id: web.id,
        file: web.file,
        label: (web.label && web.label.en) || web.file,
        note: webNote('en'),
      }
      : null,
    ...downloads.map((asset) => ({
      id: asset.id,
      file: asset.file,
      label: (asset.label && asset.label.en) || asset.file,
      note: (asset.note && asset.note.en) || '',
    })),
  ].filter(Boolean)

  const sections = []
  sections.push(`# ${productName} ${resolvedTag}`, '')
  sections.push(
    `本版本提供网页版、桌面端（Windows / macOS / Linux）与独立的命令行 \`fmn\`。` +
      `桌面端与 \`fmn\` 均无需额外依赖，网页版可直接在线使用。`,
    '',
  )
  sections.push('## 下载', '')
  sections.push('### 中文', '')
  sections.push(renderTable(zhRows, { repo, tag: resolvedTag, headers: ['系统', '链接', '备注'] }))
  sections.push('')
  sections.push('### English', '')
  sections.push(renderTable(enRows, { repo, tag: resolvedTag, headers: ['System', 'Link', 'Notes'] }))
  sections.push('')
  sections.push(
    `> 网页版无需下载即可访问；其余产物请按自己的系统与架构选择，` +
      `校验和见附件 \`SHA256SUMS.txt\`。`,
    '',
  )

  const highlights = extractChangelogHighlights(changelogText, version)
  if (highlights) {
    sections.push('## 本次更新要点', '')
    sections.push(renderHighlights(highlights))
    sections.push('')
  }

  return `${sections.join('\n').replace(/\n{3,}/g, '\n\n').trim()}\n`
}

/** CLI 入口。 */
export function runCli(argv = process.argv.slice(2)) {
  if (hasFlag(argv, '--help') || hasFlag(argv, '-h')) {
    console.log(
      [
        '用法：node scripts/release-notes.mjs [--version <v>] [--tag <tag>] [--repo <owner/repo>] [--out <文件>]',
        '',
        '选项：',
        '  --version <版本>    版本号（默认取 package.json.version）',
        '  --tag <标签>        Release 标签（默认 v<版本>）',
        '  --repo <owner/repo> 仓库（默认取 package.json 的 repository，缺省用兜底仓库）',
        '  --changelog <路径>  更新日志（默认 docs/CHANGELOG.md）',
        '  --out <文件>        写入文件（默认打印到标准输出）',
        '  --help              显示本帮助',
      ].join('\n'),
    )
    return 0
  }
  const root = repoRoot()
  const version = flagValue(argv, '--version') || readVersion(root)
  const pkg = readJson(join(root, 'package.json'))
  const repo = flagValue(argv, '--repo') || resolveRepoSlug(pkg)
  const spec = loadSpec(root)
  const changelogPath = resolve(root, flagValue(argv, '--changelog') || DEFAULT_CHANGELOG)
  const changelogText = existsSync(changelogPath) ? readText(changelogPath) : null
  const notes = buildReleaseNotes({
    version,
    tag: flagValue(argv, '--tag') || `v${version}`,
    spec,
    repo,
    changelogText,
  })
  const out = flagValue(argv, '--out')
  if (out) {
    writeFileSync(resolve(root, out), notes, 'utf8')
    console.log(`[release-notes] 已写入 ${out}`)
    return 0
  }
  process.stdout.write(notes)
  return 0
}

const isEntry = process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)
if (isEntry) {
  try {
    process.exit(runCli())
  } catch (error) {
    console.error(`[release-notes] ${error.message}`)
    process.exit(1)
  }
}
