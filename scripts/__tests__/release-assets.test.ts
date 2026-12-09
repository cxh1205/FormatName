// @vitest-environment node
/**
 * 发布脚本测试（AGENTS.md §10：发布脚本测试放在 scripts/__tests__/**）。
 *
 * 约束：
 * - 产物名只能来自 `spec/release-assets.json`，测试不对具体文件名做硬编码；
 * - 不依赖网络；
 * - 不依赖 `docs/CHANGELOG.md` 的真实内容（读取时容忍缺失）。
 */

import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { createHash } from 'node:crypto'
import { existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { dirname, join } from 'node:path'
import { inflateRawSync, gunzipSync } from 'node:zlib'
import {
  assetRelativePath,
  buildManifest,
  collectStagedAssets,
  expectedAssets,
  findAsset,
  findByExtension,
  loadSpec,
  parseTargetTriple,
  packagingFor,
  publishArtifacts,
  readVersion,
  renderSha256Sums,
  renderTemplate,
  repoRoot,
  resolveSourcePath,
  selectAssets,
  sha256File,
  stageAsset,
  validateSpec,
  verifyArtifacts,
  writeManifest,
} from '../release-assets.mjs'
import { buildReleaseNotes, extractChangelogHighlights, resolveRepoSlug } from '../release-notes.mjs'

const root = repoRoot()
const spec = loadSpec(root)
const version = readVersion(root)
const assets = expectedAssets({ spec, version })

/** 临时目录：一个用于存放伪造产物。 */
let workdir = ''

beforeAll(() => {
  workdir = mkdtempSync(join(tmpdir(), 'formatname-release-'))
})

afterAll(() => {
  if (workdir) rmSync(workdir, { recursive: true, force: true })
})

/** 按期望清单铺一份伪造产物。 */
function stageFakeAssets(dir, list = assets, content = 'fake') {
  for (const asset of list) {
    const full = join(dir, asset.path)
    mkdirSync(dirname(full), { recursive: true })
    writeFileSync(full, `${content}-${asset.file}`)
  }
}

/** 读取 zip 里的条目（用来校验归档实现）。 */
function readZipEntries(buffer) {
  const entries = new Map()
  let end = -1
  for (let index = buffer.length - 22; index >= 0; index -= 1) {
    if (buffer.readUInt32LE(index) === 0x06054b50) {
      end = index
      break
    }
  }
  expect(end).toBeGreaterThan(-1)
  const count = buffer.readUInt16LE(end + 10)
  let offset = buffer.readUInt32LE(end + 16)
  for (let index = 0; index < count; index += 1) {
    expect(buffer.readUInt32LE(offset)).toBe(0x02014b50)
    const method = buffer.readUInt16LE(offset + 10)
    const compressedSize = buffer.readUInt32LE(offset + 20)
    const nameLength = buffer.readUInt16LE(offset + 28)
    const extraLength = buffer.readUInt16LE(offset + 30)
    const commentLength = buffer.readUInt16LE(offset + 32)
    const localOffset = buffer.readUInt32LE(offset + 42)
    const name = buffer.toString('utf8', offset + 46, offset + 46 + nameLength)
    const localNameLength = buffer.readUInt16LE(localOffset + 26)
    const localExtraLength = buffer.readUInt16LE(localOffset + 28)
    const dataStart = localOffset + 30 + localNameLength + localExtraLength
    const payload = buffer.subarray(dataStart, dataStart + compressedSize)
    entries.set(name, method === 8 ? inflateRawSync(payload) : payload)
    offset += 46 + nameLength + extraLength + commentLength
  }
  return entries
}

describe('产物清单（spec/release-assets.json 是唯一来源）', () => {
  it('spec 结构合法', () => {
    expect(validateSpec(spec)).toEqual([])
  })

  it('版本号与 package.json 一致', () => {
    expect(spec.version).toBe(version)
    expect(version).toMatch(/^\d+\.\d+\.\d+/)
  })

  it('{version} 占位符被渲染成真实版本号', () => {
    expect(renderTemplate('fmn-{version}-windows-x86_64.exe', version)).toBe(`fmn-${version}-windows-x86_64.exe`)
    expect(renderTemplate('{version}', version)).toBe(version)
  })

  it('期望清单覆盖网页版、三平台安装版 / 免安装版 / 独立 CLI', () => {
    expect(assets.length).toBe(spec.assets.length + 1)
    const web = assets.filter((asset) => asset.kind === 'web')
    expect(web.length).toBe(1)

    for (const platform of ['windows', 'macos', 'linux']) {
      const scoped = assets.filter((asset) => asset.platform === platform)
      expect(scoped.some((asset) => asset.kind === 'desktop-installer')).toBe(true)
      expect(scoped.some((asset) => asset.kind === 'desktop-portable')).toBe(true)
      expect(scoped.some((asset) => asset.kind === 'cli')).toBe(true)
    }
    expect(assets.filter((asset) => asset.kind === 'desktop-installer').length).toBeGreaterThanOrEqual(3)
    expect(assets.filter((asset) => asset.kind === 'desktop-portable').length).toBeGreaterThanOrEqual(3)
    expect(assets.filter((asset) => asset.kind === 'cli').length).toBeGreaterThanOrEqual(3)
  })

  it('渲染后的文件名不含占位符且带版本号', () => {
    for (const asset of assets) {
      expect(asset.file).not.toContain('{version}')
      expect(asset.file).toContain(version)
    }
  })

  it('产物目录布局：web/、desktop/<target>/、cli/', () => {
    for (const asset of assets) {
      if (asset.kind === 'web') expect(assetRelativePath(asset)).toBe(join('web', asset.file))
      else if (asset.kind === 'cli') expect(assetRelativePath(asset)).toBe(join('cli', asset.file))
      else expect(assetRelativePath(asset)).toBe(join('desktop', asset.target, asset.file))
    }
  })

  it('打包方式按 spec 的标记与发布文件名后缀决定', () => {
    const web = assets.find((asset) => asset.kind === 'web')
    expect(packagingFor(web)).toBe('zip')
    const cli = assets.find((asset) => asset.kind === 'cli')
    expect(packagingFor(cli)).toBe('file')
  })
})

describe('齐全性校验', () => {
  it('产物齐全时通过', () => {
    const dir = join(workdir, 'complete')
    stageFakeAssets(dir)
    const report = verifyArtifacts({ dir, version, spec })
    expect(report.missing).toEqual([])
    expect(report.extra).toEqual([])
    expect(report.ok).toBe(true)
    expect(report.present.length).toBe(assets.length)
  })

  it('缺一个产物时报告缺失', () => {
    const dir = join(workdir, 'missing')
    stageFakeAssets(dir)
    const victim = assets[assets.length - 1]
    rmSync(join(dir, victim.path))
    const report = verifyArtifacts({ dir, version, spec })
    expect(report.ok).toBe(false)
    expect(report.complete).toBe(false)
    expect(report.missing.map((item) => item.id)).toEqual([victim.id])
    expect(report.missing[0].file).toBe(victim.file)
  })

  it('多出一个文件时报告多余', () => {
    const dir = join(workdir, 'extra')
    stageFakeAssets(dir)
    writeFileSync(join(dir, 'unexpected.bin'), 'x')
    const report = verifyArtifacts({ dir, version, spec })
    expect(report.ok).toBe(false)
    expect(report.complete).toBe(true)
    expect(report.extra).toContain('unexpected.bin')
  })

  it('manifest.json 与 SHA256SUMS.txt 不算多余文件', () => {
    const dir = join(workdir, 'manifest-ignored')
    stageFakeAssets(dir)
    writeManifest({ dir, version, spec })
    const report = verifyArtifacts({ dir, version, spec })
    expect(report.extra).toEqual([])
    expect(report.ok).toBe(true)
  })
})

describe('manifest 与 SHA256SUMS', () => {
  it('manifest 记录版本、时间与每个产物的元信息', () => {
    const dir = join(workdir, 'manifest')
    stageFakeAssets(dir, assets, 'payload')
    const manifest = buildManifest({ dir, version, spec, generatedAt: '2024-01-01T00:00:00.000Z' })
    expect(manifest.version).toBe(version)
    expect(manifest.generatedAt).toBe('2024-01-01T00:00:00.000Z')
    expect(manifest.assets.length).toBe(assets.length)
    expect(manifest.missing).toEqual([])
    for (const entry of manifest.assets) {
      expect(entry.file).toContain(version)
      expect(entry.platform).toBeTruthy()
      expect(entry.arch).toBeTruthy()
      expect(entry.kind).toBeTruthy()
      expect(entry.target).toBeTruthy()
      expect(entry.size).toBeGreaterThan(0)
      expect(entry.sha256).toMatch(/^[0-9a-f]{64}$/)
    }
  })

  it('sha256 与 node:crypto 的结果一致', () => {
    const dir = join(workdir, 'sha')
    stageFakeAssets(dir, assets, 'payload')
    const manifest = buildManifest({ dir, version, spec })
    for (const entry of manifest.assets) {
      const expected = createHash('sha256').update(readFileSync(join(dir, entry.path))).digest('hex')
      expect(entry.sha256).toBe(expected)
      expect(sha256File(join(dir, entry.path))).toBe(expected)
    }
  })

  it('SHA256SUMS.txt 是标准 sha256sum 格式', () => {
    const dir = join(workdir, 'sums')
    stageFakeAssets(dir, assets, 'payload')
    const manifest = buildManifest({ dir, version, spec })
    const text = renderSha256Sums(manifest)
    const lines = text.trim().split('\n')
    expect(lines.length).toBe(assets.length)
    for (const line of lines) {
      expect(line).toMatch(/^[0-9a-f]{64} {2}\S+$/)
    }
    expect(lines.some((line) => line.endsWith(assets[0].file))).toBe(true)
  })
})

describe('归档与归位', () => {
  it('网页版静态包打成 zip 且内容完整', () => {
    const dir = join(workdir, 'stage-web')
    const source = join(workdir, 'dist-fixture')
    mkdirSync(join(source, 'assets'), { recursive: true })
    writeFileSync(join(source, 'index.html'), '<!doctype html>')
    writeFileSync(join(source, 'assets', 'app.js'), 'console.log(1)')
    const web = assets.find((asset) => asset.kind === 'web')
    stageAsset({ dir, asset: web, source })
    const target = join(dir, web.path)
    expect(existsSync(target)).toBe(true)
    const entries = readZipEntries(readFileSync(target))
    expect(entries.get('index.html').toString('utf8')).toBe('<!doctype html>')
    expect(entries.get('assets/app.js').toString('utf8')).toBe('console.log(1)')
  })

  it('免安装版打成 tar.gz', () => {
    const dir = join(workdir, 'stage-tar')
    const source = join(workdir, 'FormatName')
    writeFileSync(source, 'binary')
    const asset = assets.find((item) => item.tar === true)
    expect(asset).toBeTruthy()
    stageAsset({ dir, asset, source })
    const target = join(dir, asset.path)
    const bytes = readFileSync(target)
    expect(bytes[0]).toBe(0x1f)
    expect(bytes[1]).toBe(0x8b)
    const plain = gunzipSync(bytes).toString('utf8')
    expect(plain).toContain('FormatName')
  })

  it('暂存目录里的产物按 spec 归位', () => {
    const staging = join(workdir, 'staging')
    const dir = join(workdir, 'collected')
    mkdirSync(staging, { recursive: true })
    const web = assets.find((asset) => asset.kind === 'web')
    writeFileSync(join(staging, web.file), 'zip-bytes')
    const results = collectStagedAssets({ stagingDir: staging, dir, spec, version })
    expect(results.map((item) => item.status)).toEqual(['staged'])
    expect(existsSync(join(dir, web.path))).toBe(true)
    expect(readFileSync(join(dir, web.path), 'utf8')).toBe('zip-bytes')
  })

  it('按 id 能找到期望产物', () => {
    const cli = assets.find((asset) => asset.kind === 'cli')
    expect(findAsset(assets, cli.id)).toBe(cli)
    expect(findAsset(assets, 'not-a-real-id')).toBeNull()
  })

  it('目标三元组能映射到平台与架构', () => {
    expect(parseTargetTriple('x86_64-pc-windows-msvc')).toEqual({ platform: 'windows', arch: 'x86_64' })
    expect(parseTargetTriple('aarch64-apple-darwin')).toEqual({ platform: 'macos', arch: 'aarch64' })
    expect(parseTargetTriple('x86_64-unknown-linux-gnu')).toEqual({ platform: 'linux', arch: 'x86_64' })
  })

  it('按类型与目标三元组筛选候选产物', () => {
    const cli = selectAssets(assets, { kind: 'cli', target: 'x86_64-unknown-linux-gnu' })
    expect(cli.length).toBe(1)
    expect(cli[0].platform).toBe('linux')
    const desktop = selectAssets(assets, { kind: 'desktop', target: 'aarch64-apple-darwin' })
    expect(desktop.length).toBeGreaterThanOrEqual(2)
    expect(desktop.every((asset) => asset.platform === 'macos' && asset.arch === 'aarch64')).toBe(true)
    expect(selectAssets(assets, { kind: 'web' }).length).toBe(1)
  })

  it('发布目录平铺全部附件', () => {
    const dir = join(workdir, 'publish-source')
    const publishDir = join(workdir, 'publish-target')
    stageFakeAssets(dir)
    writeManifest({ dir, version, spec })
    const copied = publishArtifacts({ dir, publishDir })
    expect(copied.length).toBe(assets.length + 2)
    expect(copied).toContain('manifest.json')
    expect(copied).toContain('SHA256SUMS.txt')
    for (const asset of assets) {
      expect(existsSync(join(publishDir, asset.file))).toBe(true)
    }
  })
})

describe('源文件解析', () => {
  it('按 spec 的 from 找到构建输出', () => {
    const base = join(workdir, 'resolve-exact')
    const file = join(base, 'release', 'fmn')
    mkdirSync(dirname(file), { recursive: true })
    writeFileSync(file, 'x')
    const found = resolveSourcePath({ from: 'release/fmn', bases: [base] })
    expect(found).toBe(file)
  })

  it('构建产物的文件名与 spec 不一致时按扩展名兜底', () => {
    // Tauri 各平台给打包产物的命名不完全一致（Linux 的 deb 用小写产品名，
    // 打包目录里的名字可能与 spec 里的 from 差一截）。精确路径找不到时，
    // 要在同一个目录里按扩展名兜底——Windows 的文件系统不区分大小写，
    // 所以这里用「分隔符不同」来真正走到兜底分支。
    const base = join(workdir, 'resolve-fallback')
    const dir = join(base, 'release', 'bundle', 'deb')
    mkdirSync(dir, { recursive: true })
    const built = join(dir, 'formatname-3.1.1-amd64.deb')
    writeFileSync(built, 'x')
    const found = resolveSourcePath({
      from: 'bundle/deb/formatname_3.1.1_amd64.deb',
      bases: [base],
    })
    expect(found).toBe(built)
  })

  it('同目录有多个候选时不猜', () => {
    const base = join(workdir, 'resolve-ambiguous')
    const dir = join(base, 'release', 'bundle', 'deb')
    mkdirSync(dir, { recursive: true })
    writeFileSync(join(dir, 'a-1.0-amd64.deb'), 'x')
    writeFileSync(join(dir, 'b-1.0-amd64.deb'), 'x')
    const found = resolveSourcePath({ from: 'bundle/deb/c-1.0-amd64.deb', bases: [base] })
    expect(found).toBeNull()
  })

  it('按扩展名查找：只有一个候选时直接用，多个候选时不猜', () => {
    const dir = join(workdir, 'find-by-ext')
    mkdirSync(dir, { recursive: true })
    writeFileSync(join(dir, 'FormatName.AppImage'), 'x')
    // 只有一个候选：直接用它（名字对不上也不猜第二个）。
    expect(findByExtension(dir, 'x.appimage', ['.appimage'])).toBe(
      join(dir, 'FormatName.AppImage'),
    )
    // 名字完全对上：优先精确匹配。
    expect(findByExtension(dir, 'formatname.appimage', ['.appimage'])).toBe(
      join(dir, 'FormatName.AppImage'),
    )
    // 目录里没有该扩展名的文件：返回 null。
    expect(findByExtension(dir, 'x.appimage', ['.deb'])).toBeNull()
  })
})

describe('Release 正文', () => {  it('含中英双表，表头固定', () => {
    const notes = buildReleaseNotes({ version, tag: `v${version}`, spec })
    expect(notes).toContain('| 系统 | 链接 | 备注 |')
    expect(notes).toContain('| System | Link | Notes |')
  })

  it('每行链接指向 Release 下载地址', () => {
    const tag = `v${version}`
    const notes = buildReleaseNotes({ version, tag, spec })
    const links = [...notes.matchAll(/\]\((https:\/\/[^)]+)\)/g)].map((match) => match[1])
    expect(links.length).toBeGreaterThanOrEqual(assets.length)
    for (const link of links) {
      expect(link).toMatch(/^https:\/\/github\.com\/[^/]+\/[^/]+\/releases\/download\/v[^/]+\/\S+$/)
      expect(link).toContain(`/releases/download/${tag}/`)
    }
  })

  it('表格覆盖全部产物', () => {
    const notes = buildReleaseNotes({ version, tag: `v${version}`, spec })
    for (const asset of assets) {
      expect(notes).toContain(`[${asset.file}]`)
    }
  })

  it('仓库缺省时用兜底仓库', () => {
    expect(resolveRepoSlug(null)).toBe('cxh1205/FormatName')
    expect(resolveRepoSlug({ repository: 'someone/other-repo' })).toBe('someone/other-repo')
    expect(resolveRepoSlug({ repository: { url: 'git+https://github.com/someone/other-repo.git' } })).toBe(
      'someone/other-repo',
    )
  })

  it('没有更新日志小节时不编造要点', () => {
    const notes = buildReleaseNotes({ version, tag: `v${version}`, spec, changelogText: null })
    expect(notes).not.toContain('本次更新要点')
    expect(notes).toContain('| 系统 | 链接 | 备注 |')
  })

  it('更新日志小节存在时提取要点，小节不存在时整段省略', () => {
    const text = ['# 更新日志', '', '## [9.9.9] — 未来版本', '', '- 还没有发生的事', ''].join('\n')
    const items = extractChangelogHighlights(text, '9.9.9')
    expect(items.map((item) => item.text)).toContain('还没有发生的事')
    expect(extractChangelogHighlights(text, '8.8.8')).toBeNull()
    const notes = buildReleaseNotes({ version: '8.8.8', tag: 'v8.8.8', spec, changelogText: text })
    expect(notes).not.toContain('本次更新要点')

    const real = ['# 更新日志', '', '## [1.2.3] — 例子', '', '### 新增', '', '- 第一条要点', '- 第二条要点', '', '## 1.2.2 — 上一个', '', '- 旧的要点', ''].join('\n')
    const realItems = extractChangelogHighlights(real, '1.2.3')
    expect(realItems.map((item) => item.text)).toContain('第一条要点')
    expect(realItems.map((item) => item.text)).not.toContain('旧的要点')
    const withHighlights = buildReleaseNotes({ version: '1.2.3', tag: 'v1.2.3', spec, changelogText: real })
    expect(withHighlights).toContain('本次更新要点')
    expect(withHighlights).toContain('第一条要点')
  })

  it('真实的更新日志读不到也不影响生成正文', () => {
    const changelog = join(root, 'docs', 'CHANGELOG.md')
    const text = existsSync(changelog) ? readFileSync(changelog, 'utf8') : null
    const notes = buildReleaseNotes({ version, tag: `v${version}`, spec, changelogText: text })
    expect(notes).toContain('| 系统 | 链接 | 备注 |')
    expect(notes).toContain('| System | Link | Notes |')
  })
})
