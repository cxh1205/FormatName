/**
 * Release 正文生成（中文表 + 英文表）。
 *
 * 规则（AGENTS.md §11）：
 * - 产物名与文案全部来自 `spec/release-assets.json`（`label` / `note` 都是 zh-CN / en 两份）；
 * - 下载链接指向 GitHub Release：`https://github.com/<owner>/<repo>/releases/download/<tag>/<file>`；
 *   `owner/repo` 从 package.json 的 `repository` 读，读不到时用默认仓库兜底；
 * - 正文**只有两张下载表**：不加更新要点、不加额外说明段落；
 * - 表格多一列 MD5（从产物目录现算），因此不再单独出校验和文件；
 * - 网页版是在线站点，不作为发布附件：表格里给站点链接，不给下载链接。
 *
 * 用法：node scripts/release-notes.mjs [--version 3.1.1] [--tag v3.1.1] [--repo <owner/repo>]
 *       [--artifacts <目录>] [--out <文件>]
 */

import { createHash } from 'node:crypto'
import { existsSync, readFileSync, writeFileSync } from 'node:fs'
import { join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import { flagValue, hasFlag, readJson } from './lib/common.mjs'
import { expectedAssets, loadSpec, readVersion, repoRoot } from './release-assets.mjs'

/** 读不到 repository 时的兜底仓库。 */
export const DEFAULT_REPO = 'cxh1205/FormatName'

/** 产物目录（算 MD5 用）。 */
export const DEFAULT_ARTIFACT_DIR = 'artifacts'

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

/** 计算文件的 MD5（十六进制小写）；文件不在就返回 null。 */
export function md5File(path) {
  if (!existsSync(path)) return null
  return createHash('md5').update(readFileSync(path)).digest('hex')
}

/** 生成一张下载表。行数据为 `{ label, note, file, md5 }`（文案已按语言取好）。 */
export function renderTable(rows, { repo, tag, headers }) {
  const lines = [`| ${headers.join(' | ')} |`, `| ${headers.map(() => '---').join(' | ')} |`]
  for (const row of rows) {
    // 没有文件（网页版是在线站点）就只留一个占位符，不给下载链接。
    const link = row.file ? `[${row.file}](${downloadUrl(repo, tag, row.file)})` : '-'
    lines.push(`| ${row.label} | ${link} | ${row.md5 || '-'} | ${row.note} |`)
  }
  return lines.join('\n')
}

/**
 * 生成 Release 正文（Markdown）。
 *
 * 正文只有两张下载表：中文一张、英文一张。
 * `buildReleaseNotes({ version, tag })` 是纯函数，可直接被测试调用。
 */
export function buildReleaseNotes({
  version,
  tag,
  spec,
  repo = DEFAULT_REPO,
  artifactsDir = null,
  productName = 'FormatName',
} = {}) {
  if (!spec) throw new Error('缺少产物清单 spec')
  const resolvedTag = tag || `v${version}`
  const assets = expectedAssets({ spec, version })

  // 网页版是在线站点，不作为发布附件：只给站点链接，不给下载链接与 MD5。
  const web = spec.web || null

  // 网页版的备注在两种语言里各补一句「在线体验」，不要把中文串进英文表。
  const WEB_SITE_SUFFIX = {
    'zh-CN': (site) => `（在线体验：[${site}](${site})）`,
    en: (site) => ` (live demo: [${site}](${site}))`,
  }

  const webNote = (locale) => {
    const note = (web && web.note && web.note[locale]) || ''
    const site = web && web.url ? web.url : ''
    const suffix = WEB_SITE_SUFFIX[locale]
    return site && suffix ? `${note}${suffix(site)}` : note
  }

  // MD5 从产物目录现算；目录里还没有产物时留空（表格里显示 `-`）。
  const digestOf = (asset) => {
    if (!artifactsDir) return null
    return md5File(join(artifactsDir, asset.path))
  }

  const zhRows = [
    web
      ? {
        id: web.id,
        file: null,
        md5: null,
        label: (web.label && web.label['zh-CN']) || '网页版',
        note: webNote('zh-CN'),
      }
      : null,
    ...assets.map((asset) => ({
      id: asset.id,
      file: asset.file,
      md5: digestOf(asset),
      label: (asset.label && asset.label['zh-CN']) || asset.file,
      note: (asset.note && asset.note['zh-CN']) || '',
    })),
  ].filter(Boolean)

  const enRows = [
    web
      ? {
        id: web.id,
        file: null,
        md5: null,
        label: (web.label && web.label.en) || 'Web version',
        note: webNote('en'),
      }
      : null,
    ...assets.map((asset) => ({
      id: asset.id,
      file: asset.file,
      md5: digestOf(asset),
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
  sections.push(
    renderTable(zhRows, { repo, tag: resolvedTag, headers: ['系统', '链接', 'MD5', '备注'] }),
  )
  sections.push('')
  sections.push('### English', '')
  sections.push(
    renderTable(enRows, { repo, tag: resolvedTag, headers: ['System', 'Link', 'MD5', 'Notes'] }),
  )
  sections.push('')

  return `${sections.join('\n').replace(/\n{3,}/g, '\n\n').trim()}\n`
}

/** CLI 入口。 */
export function runCli(argv = process.argv.slice(2)) {
  if (hasFlag(argv, '--help') || hasFlag(argv, '-h')) {
    console.log(
      [
        '用法：node scripts/release-notes.mjs [--version <v>] [--tag <tag>] [--repo <owner/repo>]',
        '                        [--artifacts <目录>] [--out <文件>]',
        '',
        '选项：',
        '  --version <版本>    版本号（默认取 package.json.version）',
        '  --tag <标签>        Release 标签（默认 v<版本>）',
        '  --repo <owner/repo> 仓库（默认取 package.json 的 repository，缺省用兜底仓库）',
        '  --artifacts <目录>  产物目录（算表格里的 MD5，默认 artifacts）',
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
  const artifactsDir = resolve(root, flagValue(argv, '--artifacts') || DEFAULT_ARTIFACT_DIR)
  const notes = buildReleaseNotes({
    version,
    tag: flagValue(argv, '--tag') || `v${version}`,
    spec,
    repo,
    artifactsDir,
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
