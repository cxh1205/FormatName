/**
 * 发布产物清单、齐全性校验与发布目录组装。
 *
 * 规则（AGENTS.md §6、§11）：
 * - 产物命名的**唯一来源**是 `spec/release-assets.json`（`{version}` 是版本号占位符）；
 *   本文件不硬编码任何产物文件名。
 * - 版本唯一来源是 `package.json.version`。
 * - 产物目录 `artifacts/`：`web/`、`desktop/<target>/`、`cli/`，外加 `manifest.json` 与 `SHA256SUMS.txt`。
 * - 齐全性校验失败必须以非 0 退出码结束，供 CI 在创建 Release 之前拦截。
 *
 * 用法：
 *   node scripts/release-assets.mjs [--dir artifacts] [--version <v>] [--check] [--manifest] [--json]
 *   node scripts/release-assets.mjs --stage <产物 id> [--source <路径>] [--base <目录>] [--dir artifacts]
 *   node scripts/release-assets.mjs --stage-all [--base <目录>] [--kind <类型>] [--dir artifacts] [--strict]
 *   node scripts/release-assets.mjs --stage-target <三元组> [--base <目录>] [--kind <类型>] [--dir artifacts] [--strict]
 *   node scripts/release-assets.mjs --collect <暂存目录> [--dir artifacts]
 *   node scripts/release-assets.mjs --dir artifacts --publish-dir <发布目录>
 *   node scripts/release-assets.mjs --help
 */

import { createHash } from 'node:crypto'
import {
  copyFileSync,
  existsSync,
  mkdirSync,
  readdirSync,
  readFileSync,
  statSync,
  writeFileSync,
} from 'node:fs'
import { basename, dirname, extname, isAbsolute, join, relative, resolve, sep } from 'node:path'
import { fileURLToPath } from 'node:url'
import { deflateRawSync, gzipSync } from 'node:zlib'
import { flagValue, hasFlag, readJson } from './lib/common.mjs'

/** 产物目录的默认位置（AGENTS.md §6）。 */
export const DEFAULT_ARTIFACT_DIR = 'artifacts'

/** 产物清单文件（AGENTS.md §6：命名唯一来源）。 */
export const RELEASE_ASSETS_SPEC = join('spec', 'release-assets.json')

/** 清单与校验和的文件名。 */
export const MANIFEST_FILE = 'manifest.json'
export const SHA256SUMS_FILE = 'SHA256SUMS.txt'

/** 仓库根目录（本脚本位于 <root>/scripts 下）。 */
export function repoRoot() {
  return resolve(dirname(fileURLToPath(import.meta.url)), '..')
}

/** 读取并校验产物清单 spec。 */
export function loadSpec(root = repoRoot()) {
  const path = join(root, RELEASE_ASSETS_SPEC)
  const spec = readJson(path)
  if (!spec || typeof spec !== 'object' || spec.__parseError) {
    throw new Error(`无法读取 ${RELEASE_ASSETS_SPEC}${spec?.__parseError ? `：${spec.__parseError}` : ''}`)
  }
  const problems = validateSpec(spec)
  if (problems.length > 0) {
    throw new Error(`${RELEASE_ASSETS_SPEC} 不合法：\n  - ${problems.join('\n  - ')}`)
  }
  return spec
}

/** 校验产物清单 spec 的结构。返回问题清单（空数组表示合法）。 */
export function validateSpec(spec) {
  const problems = []
  if (!spec || typeof spec !== 'object') return ['spec 必须是对象']
  if (typeof spec.version !== 'string' || spec.version.length === 0) problems.push('缺少 version')
  if (!spec.web || typeof spec.web !== 'object') {
    problems.push('缺少 web 条目')
  } else {
    if (typeof spec.web.file !== 'string' || !spec.web.file.includes('{version}')) {
      problems.push('web.file 必须是含 {version} 占位符的文件名')
    }
    if (typeof spec.web.url !== 'string' || !spec.web.url.startsWith('http')) {
      problems.push('web.url 必须是完整网址')
    }
  }
  if (!Array.isArray(spec.assets) || spec.assets.length === 0) {
    problems.push('assets 必须是非空数组')
    return problems
  }
  const ids = new Set()
  const files = new Set()
  for (const asset of spec.assets) {
    const where = asset && typeof asset.id === 'string' ? asset.id : '(缺少 id)'
    if (!asset || typeof asset !== 'object') {
      problems.push('assets 里存在非对象条目')
      continue
    }
    for (const field of ['id', 'kind', 'target', 'platform', 'arch', 'file']) {
      if (typeof asset[field] !== 'string' || asset[field].length === 0) {
        problems.push(`${where} 缺少 ${field}`)
      }
    }
    if (typeof asset.file === 'string' && !asset.file.includes('{version}')) {
      problems.push(`${where} 的 file 必须含 {version} 占位符`)
    }
    if (typeof asset.label !== 'object' || typeof asset.note !== 'object') {
      problems.push(`${where} 缺少 label / note`)
    } else {
      for (const locale of ['zh-CN', 'en']) {
        if (typeof asset.label[locale] !== 'string') problems.push(`${where} 的 label 缺少 ${locale}`)
        if (typeof asset.note[locale] !== 'string') problems.push(`${where} 的 note 缺少 ${locale}`)
      }
    }
    if (ids.has(asset.id)) problems.push(`产物 id 重复：${asset.id}`)
    ids.add(asset.id)
    if (files.has(asset.file)) problems.push(`产物文件名重复：${asset.file}`)
    files.add(asset.file)
  }
  return problems
}

/** 版本唯一来源：package.json.version。 */
export function readVersion(root = repoRoot()) {
  const pkg = readJson(join(root, 'package.json'))
  const version = pkg && typeof pkg.version === 'string' ? pkg.version : null
  if (!version) throw new Error('无法读取 package.json.version')
  return version
}

/** 把 `{version}` 占位符替换成真实版本号。 */
export function renderTemplate(template, version) {
  if (typeof template !== 'string') return ''
  return template.replace(/\{version\}/g, version)
}

/** 产物在 `artifacts/` 里的相对路径：`web/`、`desktop/<target>/`、`cli/`。 */
export function assetRelativePath(asset) {
  if (asset.kind === 'web') return join('web', asset.file)
  if (asset.kind === 'cli') return join('cli', asset.file)
  return join('desktop', asset.target, asset.file)
}

/** 打包方式：spec 的 `zip` / `tar` 标记优先，其次看发布文件名后缀。 */
export function packagingFor(asset) {
  if (asset.zip === true) return 'zip'
  if (asset.tar === true) return 'tar'
  if (asset.file.endsWith('.zip')) return 'zip'
  if (asset.file.endsWith('.tar.gz')) return 'tar'
  return 'file'
}

/**
 * 期望产物清单：网页版静态包 + 各平台安装版 / 免安装版 / 独立 CLI。
 * 全部字段来自 spec，这里只负责渲染版本号与补齐推导字段。
 */
export function expectedAssets({ spec, version }) {
  if (!spec) throw new Error('缺少产物清单 spec')
  if (!version) throw new Error('缺少版本号')
  const assets = []
  if (spec.web) {
    assets.push({
      id: spec.web.id,
      kind: spec.web.kind,
      target: 'web',
      platform: 'web',
      arch: 'web',
      file: renderTemplate(spec.web.file, version),
      template: spec.web.file,
      url: spec.web.url,
      label: spec.web.label || {},
      note: spec.web.note || {},
      from: null,
      zip: undefined,
      tar: undefined,
    })
  }
  for (const asset of spec.assets || []) {
    assets.push({
      id: asset.id,
      kind: asset.kind,
      target: asset.target,
      platform: asset.platform,
      arch: asset.arch,
      file: renderTemplate(asset.file, version),
      template: asset.file,
      url: null,
      label: asset.label || {},
      note: asset.note || {},
      from: asset.from ? renderTemplate(asset.from, version) : null,
      fromTemplate: asset.from || null,
      zip: asset.zip,
      tar: asset.tar,
    })
  }
  for (const asset of assets) asset.path = assetRelativePath(asset)
  return assets
}

/** 按 id 找一条期望产物。 */
export function findAsset(assets, id) {
  return assets.find((asset) => asset.id === id) || null
}

/** 递归列出目录下的全部文件（不跳过任何目录）。 */
export function listFiles(dir) {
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
      if (entry.isDirectory()) stack.push(full)
      else out.push(full)
    }
  }
  return out.sort()
}

/** 相对路径统一成正斜杠。 */
export function toPosix(path) {
  return path.split(sep).join('/')
}

/** 路径是否已是绝对路径。 */
export function isAbsolutePath(path) {
  return isAbsolute(path)
}

/** 计算文件的 sha256（十六进制小写）。 */
export function sha256File(path) {
  return createHash('sha256').update(readFileSync(path)).digest('hex')
}

/** 计算字节块的 sha256（十六进制小写）。 */
export function sha256(buffer) {
  return createHash('sha256').update(buffer).digest('hex')
}

/**
 * 齐全性校验：检查期望产物是否齐全、是否多出意外文件。
 *
 * 返回 `{ ok, missing, extra, present, expected }`：
 * - `missing`：缺失的产物（带 id / file / path）；
 * - `extra`：产物目录里多出来的文件（相对路径）。
 */
export function verifyArtifacts({ dir, version, spec }) {
  const expected = expectedAssets({ spec, version })
  const missing = []
  const present = []
  for (const asset of expected) {
    const full = join(dir, asset.path)
    if (existsSync(full) && statSync(full).isFile()) present.push(asset)
    else missing.push({ id: asset.id, file: asset.file, path: toPosix(asset.path) })
  }
  const expectedPaths = new Set(expected.map((asset) => toPosix(asset.path)))
  const extra = []
  for (const file of listFiles(dir)) {
    const rel = toPosix(relative(dir, file))
    if (rel === MANIFEST_FILE || rel === SHA256SUMS_FILE) continue
    if (!expectedPaths.has(rel)) extra.push(rel)
  }
  return {
    ok: missing.length === 0 && extra.length === 0,
    complete: missing.length === 0,
    missing,
    extra,
    present,
    expected,
  }
}

/** 生成 manifest.json 的内容。 */
export function buildManifest({ dir, version, spec, generatedAt }) {
  const expected = expectedAssets({ spec, version })
  const assets = []
  const missing = []
  for (const asset of expected) {
    const full = join(dir, asset.path)
    if (!existsSync(full) || !statSync(full).isFile()) {
      missing.push(asset.id)
      continue
    }
    assets.push({
      id: asset.id,
      kind: asset.kind,
      target: asset.target,
      platform: asset.platform,
      arch: asset.arch,
      file: asset.file,
      path: toPosix(asset.path),
      size: statSync(full).size,
      sha256: sha256File(full),
    })
  }
  return {
    version,
    generatedAt: generatedAt || new Date().toISOString(),
    generator: 'scripts/release-assets.mjs',
    assets,
    missing,
  }
}

/** 生成 SHA256SUMS.txt 的内容（标准 sha256sum 格式：`<hash>  <文件名>`）。 */
export function renderSha256Sums(manifest) {
  const lines = (manifest.assets || [])
    .slice()
    .sort((a, b) => (a.file < b.file ? -1 : a.file > b.file ? 1 : 0))
    .map((asset) => `${asset.sha256}  ${asset.file}`)
  return lines.length > 0 ? `${lines.join('\n')}\n` : ''
}

/** 把 manifest.json 与 SHA256SUMS.txt 写进产物目录。 */
export function writeManifest({ dir, version, spec, generatedAt }) {
  const manifest = buildManifest({ dir, version, spec, generatedAt })
  mkdirSync(dir, { recursive: true })
  const manifestPath = join(dir, MANIFEST_FILE)
  const sumsPath = join(dir, SHA256SUMS_FILE)
  writeFileSync(manifestPath, `${JSON.stringify(manifest, null, 2)}\n`, 'utf8')
  writeFileSync(sumsPath, renderSha256Sums(manifest), 'utf8')
  return { manifest, manifestPath, sumsPath }
}

/** 把发布产物平铺到发布目录（GitHub Release 的附件是平铺的）。 */
export function publishArtifacts({ dir, publishDir }) {
  const files = [
    { source: join(dir, MANIFEST_FILE), name: MANIFEST_FILE },
    { source: join(dir, SHA256SUMS_FILE), name: SHA256SUMS_FILE },
    ...listFiles(dir)
      .filter((file) => basename(file) !== MANIFEST_FILE && basename(file) !== SHA256SUMS_FILE)
      .map((file) => ({ source: file, name: basename(file) })),
  ]
  const copied = []
  mkdirSync(publishDir, { recursive: true })
  for (const file of files) {
    if (!existsSync(file.source) || !statSync(file.source).isFile()) continue
    const dest = join(publishDir, file.name)
    copyFileSync(file.source, dest)
    copied.push(file.name)
  }
  return copied.sort()
}

// ---------------------------------------------------------------------------
// 归档：最小 zip / tar 实现（不依赖系统 tar、zip 命令，跨平台一致）
// ---------------------------------------------------------------------------

const CRC_TABLE = (() => {
  const table = new Int32Array(256)
  for (let index = 0; index < 256; index += 1) {
    let value = index
    for (let bit = 0; bit < 8; bit += 1) {
      value = value & 1 ? 0xedb88320 ^ (value >>> 1) : value >>> 1
    }
    table[index] = value
  }
  return table
})()

/** CRC32（zip 用）。 */
export function crc32(buffer) {
  let crc = -1
  for (let index = 0; index < buffer.length; index += 1) {
    crc = (crc >>> 8) ^ CRC_TABLE[(crc ^ buffer[index]) & 0xff]
  }
  return (crc ^ -1) >>> 0
}

/** DOS 时间戳（zip 用）。 */
function dosDateTime(date) {
  const year = Math.max(1980, date.getFullYear())
  const time = (date.getHours() << 11) | (date.getMinutes() << 5) | Math.floor(date.getSeconds() / 2)
  const day = ((year - 1980) << 9) | ((date.getMonth() + 1) << 5) | date.getDate()
  return { time, date: day }
}

/**
 * 生成 zip 字节流。
 *
 * `entries` 形如 `[{ name, data }]`，`name` 用正斜杠。
 */
export function buildZip(entries, { modifiedAt = new Date() } = {}) {
  const localChunks = []
  const centralChunks = []
  let offset = 0
  const { time, date } = dosDateTime(modifiedAt)
  for (const entry of entries) {
    const name = Buffer.from(String(entry.name).split(sep).join('/'), 'utf8')
    const data = Buffer.isBuffer(entry.data) ? entry.data : Buffer.from(entry.data)
    const deflated = deflateRawSync(data, { level: 9 })
    const useDeflate = deflated.length < data.length
    const payload = useDeflate ? deflated : data
    const method = useDeflate ? 8 : 0
    const crc = crc32(data)

    const local = Buffer.alloc(30)
    local.writeUInt32LE(0x04034b50, 0)
    local.writeUInt16LE(20, 4)
    local.writeUInt16LE(0, 6)
    local.writeUInt16LE(method, 8)
    local.writeUInt16LE(time, 10)
    local.writeUInt16LE(date, 12)
    local.writeUInt32LE(crc, 14)
    local.writeUInt32LE(payload.length, 18)
    local.writeUInt32LE(data.length, 22)
    local.writeUInt16LE(name.length, 26)
    local.writeUInt16LE(0, 28)
    localChunks.push(local, name, payload)

    const central = Buffer.alloc(46)
    central.writeUInt32LE(0x02014b50, 0)
    central.writeUInt16LE(20, 4)
    central.writeUInt16LE(20, 6)
    central.writeUInt16LE(0, 8)
    central.writeUInt16LE(method, 10)
    central.writeUInt16LE(time, 12)
    central.writeUInt16LE(date, 14)
    central.writeUInt32LE(crc, 16)
    central.writeUInt32LE(payload.length, 20)
    central.writeUInt32LE(data.length, 24)
    central.writeUInt16LE(name.length, 28)
    central.writeUInt16LE(0, 30)
    central.writeUInt16LE(0, 32)
    central.writeUInt16LE(0, 34)
    central.writeUInt32LE((0o100644 << 16) >>> 0, 38)
    central.writeUInt32LE(offset, 42)
    centralChunks.push(central, name)

    offset += local.length + name.length + payload.length
  }
  const centralBuffer = Buffer.concat(centralChunks)
  const end = Buffer.alloc(22)
  end.writeUInt32LE(0x06054b50, 0)
  end.writeUInt16LE(0, 4)
  end.writeUInt16LE(0, 6)
  end.writeUInt16LE(entries.length, 8)
  end.writeUInt16LE(entries.length, 10)
  end.writeUInt32LE(centralBuffer.length, 12)
  end.writeUInt32LE(offset, 16)
  end.writeUInt16LE(0, 20)
  return Buffer.concat([...localChunks, centralBuffer, end])
}

/** 生成 tar 字节流（ustar）。`entries` 形如 `[{ name, data, type }]`。 */
export function buildTar(entries, { mtime = 0 } = {}) {
  const chunks = []
  for (const entry of entries) {
    const data = Buffer.isBuffer(entry.data) ? entry.data : Buffer.from(entry.data || '')
    const name = String(entry.name).split(sep).join('/')
    const header = Buffer.alloc(512)
    header.write(name.slice(0, 100), 0, 'utf8')
    header.write((entry.mode || 0o644).toString(8).padStart(7, '0') + '\0', 100, 'ascii')
    header.write('0000000\0', 108, 'ascii')
    header.write('0000000\0', 116, 'ascii')
    header.write(data.length.toString(8).padStart(11, '0') + '\0', 124, 'ascii')
    header.write(Math.floor(mtime).toString(8).padStart(11, '0') + '\0', 136, 'ascii')
    header.write('        ', 148, 'ascii')
    header.write(entry.type || '0', 156, 'ascii')
    header.write('ustar\0', 257, 'ascii')
    header.write('00', 263, 'ascii')
    header.write('root\0', 265, 'ascii')
    header.write('root\0', 297, 'ascii')
    let checksum = 0
    for (const byte of header) checksum += byte
    header.write(checksum.toString(8).padStart(6, '0') + '\0 ', 148, 'ascii')
    chunks.push(header)
    if (data.length > 0) {
      const padding = (512 - (data.length % 512)) % 512
      chunks.push(data, Buffer.alloc(padding))
    }
  }
  chunks.push(Buffer.alloc(1024))
  return Buffer.concat(chunks)
}

/** 打包一个目录为 zip（目录名保留在条目名前缀里，等价于 `zip --keepParent`）。 */
export function zipDirectory(sourceDir, { prefix = '' } = {}) {
  const entries = listFiles(sourceDir).map((file) => ({
    name: `${prefix}${toPosix(relative(sourceDir, file))}`,
    data: readFileSync(file),
  }))
  return buildZip(entries, { modifiedAt: statSync(sourceDir).mtime })
}

/** 打包一个文件或目录为 tar.gz（条目名相对源目录的父目录）。 */
export function tarDirectory(source, { prefix = '' } = {}) {
  const stat = statSync(source)
  if (!stat.isDirectory()) {
    const data = readFileSync(source)
    return gzipSync(buildTar([{ name: `${prefix}${basename(source)}`, data }]))
  }
  const entries = listFiles(source).map((file) => ({
    name: `${prefix}${toPosix(relative(source, file))}`,
    data: readFileSync(file),
  }))
  return gzipSync(buildTar(entries, { mtime: Math.floor(stat.mtime.getTime() / 1000) }))
}

/** 按产物声明的打包方式把源文件变成发布产物。 */
export function packageSource({ asset, source, dest }) {
  const packaging = packagingFor(asset)
  const stat = statSync(source)
  mkdirSync(dirname(dest), { recursive: true })
  if (packaging === 'zip') {
    // spec 标了 zip 的产物（如 macOS 的 .app）保留顶层目录；其余（网页版静态包）把内容放在压缩包根下。
    const keepParent = asset.zip === true
    const buffer = stat.isDirectory()
      ? zipDirectory(source, { prefix: keepParent ? `${basename(source)}/` : '' })
      : buildZip([{ name: basename(source), data: readFileSync(source) }])
    writeFileSync(dest, buffer)
  } else if (packaging === 'tar') {
    const buffer = tarDirectory(source, { prefix: stat.isDirectory() ? `${basename(source)}/` : '' })
    writeFileSync(dest, buffer)
  } else {
    copyFileSync(source, dest)
  }
  return dest
}

/** 把一个产物放进产物目录（按 spec 归位并使用发布名）。 */
export function stageAsset({ dir, asset, source }) {
  const dest = join(dir, asset.path)
  return packageSource({ asset, source, dest })
}

/**
 * 在候选路径里挑第一个存在的（先文件后目录），并兼容 Windows 的 `.exe` 后缀。
 */
export function resolveExistingPath(candidates) {
  const expanded = []
  for (const candidate of candidates) {
    expanded.push(candidate)
    if (!candidate.endsWith('.exe')) expanded.push(`${candidate}.exe`)
  }
  for (const candidate of expanded) {
    if (existsSync(candidate) && statSync(candidate).isFile()) return candidate
  }
  for (const candidate of expanded) {
    if (existsSync(candidate) && statSync(candidate).isDirectory()) return candidate
  }
  return null
}

/**
 * 在「打包目录」里按扩展名兜底找产物。
 *
 * Tauris 各平台给打包产物的命名不完全一致（例如 Linux 的 deb 用小写的产品名，
 * AppImage 用另一种大小写组合），spec 里的 `from` 是**期望**路径而不是契约。
 * 精确路径找不到时，就在同一个目录里按扩展名找：
 * - 先按「文件名忽略大小写相等」匹配；
 * - 只有一个候选时直接用它；
 * - 多个候选时要求唯一（否则宁可报缺，也不猜）。
 *
 * @param {string} dir 目录
 * @param {string} expectedName spec 里写的文件名
 * @param {string[]} extensions 允许的扩展名
 */
export function findByExtension(dir, expectedName, extensions) {
  if (!existsSync(dir)) return null
  let entries = []
  try {
    entries = readdirSync(dir, { withFileTypes: true })
  } catch {
    return null
  }
  const matches = entries.filter(
    (entry) =>
      !entry.isDirectory() && extensions.includes(extname(entry.name).toLowerCase()),
  )
  if (matches.length === 0) return null
  const lower = expectedName.toLowerCase()
  const exact = matches.find((entry) => entry.name.toLowerCase() === lower)
  if (exact) return join(dir, exact.name)
  if (matches.length === 1) return join(dir, matches[0].name)
  return null
}

/** 按扩展名推断打包产物的兜底扩展名列表。 */
function extensionsFor(from) {
  const ext = extname(from).toLowerCase()
  if (!ext) return []
  if (ext === '.app') return ['.app']
  if (ext === '.tar.gz') return ['.gz', '.tgz']
  return [ext]
}

/**
 * 解析产物源文件路径。
 *
 * spec 的 `from` 字段写法不统一（`bundle/...` 相对 `target/release`，`release/...` 相对 `target`），
 * 因此按候选根目录逐一尝试，命中第一个存在的路径；都找不到时再按扩展名在打包目录里兜底。
 */
export function resolveSourcePath({ from, bases = [], roots = [] }) {
  if (!from) return null
  const rest = from.replace(/\\/g, '/').replace(/^\.\//, '')
  const stripped = rest.startsWith('release/') ? rest.slice('release/'.length) : null
  const candidates = []
  for (const base of [...bases, ...roots]) {
    const root = base ? join(base) : '.'
    candidates.push(join(root, rest))
    if (stripped) candidates.push(join(root, stripped))
    candidates.push(join(root, 'release', rest))
  }
  candidates.push(rest)
  const exact = resolveExistingPath(candidates)
  if (exact) return exact

  // 兜底：按扩展名在打包目录里找（见 findByExtension 的说明）。
  const extensions = extensionsFor(rest)
  if (extensions.length === 0) return null
  const dirName = rest.includes('/') ? rest.slice(0, rest.lastIndexOf('/')) : ''
  const baseName = rest.includes('/') ? rest.slice(rest.lastIndexOf('/') + 1) : rest
  for (const base of [...bases, ...roots]) {
    const root = base ? join(base) : '.'
    const dirs = [join(root, dirName), join(root, 'release', dirName)]
    for (const dir of dirs) {
      const found = findByExtension(dir, baseName, extensions)
      if (found) return found
    }
  }
  return null
}

/** 常见的构建输出根目录（按优先级）。 */
export const DEFAULT_SOURCE_ROOTS = [
  'target',
  'target/release',
  'src-tauri/target',
  'src-tauri/target/release',
  '.',
]

/** 解析 Rust 目标三元组 → `{ platform, arch }`（与 spec 里的 platform / arch 对齐）。 */
export function parseTargetTriple(triple) {
  const text = String(triple || '')
  let platform = 'unknown'
  if (text.includes('windows')) platform = 'windows'
  else if (text.includes('darwin')) platform = 'macos'
  else if (text.includes('linux')) platform = 'linux'
  let arch = 'unknown'
  if (text.includes('aarch64')) arch = 'aarch64'
  else if (text.includes('x86_64')) arch = 'x86_64'
  return { platform, arch }
}

/**
 * 按产物类型与目标三元组筛选候选产物。
 *
 * `kind` 取 `cli` / `desktop`（安装版 + 免安装版）/ `desktop-installer` / `desktop-portable`。
 */
export function selectAssets(assets, { kind, target } = {}) {
  // 网页版的源目录（dist/）不在 spec 的 from 字段里，只能用 --stage web --source 指定。
  let list = kind === 'web' ? assets.filter((asset) => asset.kind === 'web') : assets.filter((asset) => asset.kind !== 'web')
  if (kind) {
    const kinds = kind === 'desktop' ? ['desktop-installer', 'desktop-portable'] : [kind]
    list = list.filter((asset) => kinds.includes(asset.kind))
  }
  if (target) {
    const { platform, arch } = parseTargetTriple(target)
    list = list.filter((asset) => asset.platform === platform && asset.arch === arch)
  }
  return list
}

/**
 * 列出解析产物源文件时**实际查找过**的目录（用于失败时的诊断输出）。
 *
 * @param {string} from spec 里的 from 字段
 * @param {string[]} bases 显式给的根目录
 * @param {string[]} roots 默认的根目录
 */
export function searchedDirectories({ from, bases = [], roots = [] }) {
  if (!from) return []
  const rest = from.replace(/\\/g, '/').replace(/^\.\//, '')
  const dirName = rest.includes('/') ? rest.slice(0, rest.lastIndexOf('/')) : ''
  const dirs = []
  for (const base of [...bases, ...roots]) {
    const root = base ? join(base) : '.'
    if (dirName) dirs.push(join(root, dirName))
    dirs.push(join(root, 'release', dirName))
  }
  return dirs.filter((dir) => dir !== join('release', '') && dir !== 'release/')
}

/** 按 spec 解析源文件并把一批产物归位。 */
export function stageResolvedAssets({ dir, candidates, bases = [], roots = [] }) {
  const staged = []
  const missing = []
  for (const asset of candidates) {
    const source = resolveSourcePath({ from: asset.from, bases, roots })
    if (!source) {
      missing.push(asset)
      continue
    }
    stageAsset({ dir, asset, source })
    staged.push(asset)
  }
  return { staged, missing }
}

/**
 * 把暂存目录里的产物按 spec 归位到产物目录。
 *
 * 暂存文件用发布名（`--stage` 阶段已经改名），这里按文件名匹配期望产物。
 */
export function collectStagedAssets({ stagingDir, dir, spec, version }) {
  const expected = expectedAssets({ spec, version })
  const byFile = new Map(expected.map((asset) => [asset.file, asset]))
  const results = []
  for (const file of listFiles(stagingDir)) {
    const name = basename(file)
    const asset = byFile.get(name)
    if (!asset) {
      results.push({ file: name, status: 'unknown' })
      continue
    }
    const dest = join(dir, asset.path)
    mkdirSync(dirname(dest), { recursive: true })
    copyFileSync(file, dest)
    results.push({ file: name, status: 'staged', path: toPosix(asset.path), dest })
  }
  return results
}

// ---------------------------------------------------------------------------
// CLI
// ---------------------------------------------------------------------------

const USAGE = `用法：
  node scripts/release-assets.mjs [--dir artifacts] [--version <v>] [--check] [--manifest] [--json]
  node scripts/release-assets.mjs --stage <产物 id> [--source <路径>] [--base <目录>] [--dir artifacts]
  node scripts/release-assets.mjs --stage-all [--base <目录>] [--kind <类型>] [--dir artifacts] [--strict]
  node scripts/release-assets.mjs --stage-target <三元组> [--base <目录>] [--kind <类型>] [--dir artifacts] [--strict]
  node scripts/release-assets.mjs --collect <暂存目录> [--dir artifacts]
  node scripts/release-assets.mjs --dir artifacts --publish-dir <发布目录>

选项：
  --dir <目录>        产物目录（默认 artifacts）
  --version <版本>    版本号（默认取 package.json.version）
  --check             校验产物齐全性，不齐全时以非 0 退出码结束
  --manifest          生成 manifest.json 与 SHA256SUMS.txt
  --stage <产物 id>   按 spec 把一个产物放进产物目录（发布名来自 spec）
  --stage-all         按 spec 的 from 字段解析并归位全部产物
  --stage-target <三元组> 归位该目标三元组对应的产物（如 x86_64-unknown-linux-gnu）
  --kind <类型>       限定产物类型：cli / desktop / desktop-installer / desktop-portable
  --source <路径>     --stage 的源文件（默认按 spec 的 from 字段解析）
  --base <目录>       源文件根目录（给了它就只在它下面找）
  --strict            归位时若缺少候选产物则以非 0 退出码结束
  --collect <目录>    把暂存目录里的产物按 spec 归位
  --publish-dir <目录> 把产物平铺到发布目录
  --json              输出机器可读结果
  --help              显示本帮助
`

/** CLI 入口。 */
export function runCli(argv = process.argv.slice(2)) {
  if (hasFlag(argv, '--help') || hasFlag(argv, '-h')) {
    console.log(USAGE)
    return 0
  }
  const root = repoRoot()
  const dir = resolve(root, flagValue(argv, '--dir') || DEFAULT_ARTIFACT_DIR)
  const version = flagValue(argv, '--version') || readVersion(root)
  const spec = loadSpec(root)
  const json = hasFlag(argv, '--json')

  const stage = flagValue(argv, '--stage')
  const stageAll = hasFlag(argv, '--stage-all')
  const stageTarget = flagValue(argv, '--stage-target')
  const base = flagValue(argv, '--base')
  const bases = base ? [base] : []
  // 除了显式给的 --base，还要把「常见构建输出根目录」一起兜住：
  // cargo 到底把产物放在 target/<三元组>/release 还是 target/release，
  // 取决于构建命令有没有真的带上 --target，两者都试一遍更稳。
  const stageRoots = stageTarget
    ? [join('target', stageTarget), join('target', stageTarget, 'release')]
    : []
  const roots = [...stageRoots, ...DEFAULT_SOURCE_ROOTS]
  const kind = flagValue(argv, '--kind')

  if (stage || stageAll || stageTarget) {
    const assets = expectedAssets({ spec, version })
    if (stage) {
      const asset = findAsset(assets, stage)
      if (!asset) {
        console.error(`[release-assets] 未知产物 id：${stage}`)
        console.error(`[release-assets] 可用 id：${assets.map((item) => item.id).join('、')}`)
        return 1
      }
      const explicit = flagValue(argv, '--source')
      const source = explicit
        ? resolveExistingPath([isAbsolutePath(explicit) ? explicit : join(root, explicit)])
        : resolveSourcePath({ from: asset.from, bases, roots })
      if (!source || !existsSync(source)) {
        console.error(`[release-assets] 找不到产物源文件（id：${stage}，from：${asset.from || '（无）'}）`)
        return 1
      }
      const dest = stageAsset({ dir, asset, source })
      console.log(`[release-assets] 已归位 ${asset.id} → ${toPosix(relative(root, dest))}`)
      return 0
    }

    const candidates = selectAssets(assets, { kind, target: stageTarget })
    if (candidates.length === 0) {
      console.error(`[release-assets] 没有匹配的产物（kind：${kind || '全部'}，target：${stageTarget || '全部'}）`)
      return 1
    }
    const { staged, missing } = stageResolvedAssets({ dir, candidates, bases, roots })
    for (const asset of staged) {
      console.log(`[release-assets] 已归位 ${asset.id} → ${toPosix(asset.path)}`)
    }
    if (missing.length > 0) {
      console.error(`[release-assets] 有 ${missing.length} 个产物找不到构建输出：`)
      for (const asset of missing) {
        console.error(`  - ${asset.file}（${asset.id}，from：${asset.from || '（无）'}）`)
        // 把「找过哪些目录、目录里有什么」一并打出来，省得再猜一轮。
        for (const dir of searchedDirectories({ from: asset.from, bases, roots })) {
          let names = []
          try {
            names = readdirSync(dir).sort()
          } catch {
            names = []
          }
          console.error(`      ${dir} → ${names.length > 0 ? names.join('、') : '（不存在或为空）'}`)
        }
      }
    }
    if (hasFlag(argv, '--strict') && missing.length > 0) return 1
    return 0
  }

  const collect = flagValue(argv, '--collect')
  if (collect) {
    const results = collectStagedAssets({
      stagingDir: resolve(root, collect),
      dir,
      spec,
      version,
    })
    const unknown = results.filter((item) => item.status === 'unknown')
    for (const item of results) {
      if (item.status === 'staged') console.log(`[release-assets] 已归位 ${item.file} → ${item.path}`)
    }
    if (unknown.length > 0) {
      console.error(`[release-assets] 有 ${unknown.length} 个文件不在 spec 里：`)
      for (const item of unknown) console.error(`  - ${item.file}`)
      return 1
    }
    return 0
  }

  const publishDir = flagValue(argv, '--publish-dir')
  if (publishDir) {
    const copied = publishArtifacts({ dir, publishDir: resolve(root, publishDir) })
    console.log(`[release-assets] 已平铺 ${copied.length} 个文件到 ${publishDir}`)
    return 0
  }

  const report = verifyArtifacts({ dir, version, spec })
  if (hasFlag(argv, '--manifest')) {
    const { manifest } = writeManifest({ dir, version, spec })
    console.log(`[release-assets] 已写入 ${MANIFEST_FILE}（${manifest.assets.length} 个产物）与 ${SHA256SUMS_FILE}`)
  }

  if (json) {
    console.log(
      JSON.stringify(
        {
          version,
          dir: toPosix(relative(root, dir)),
          ok: report.ok,
          complete: report.complete,
          missing: report.missing,
          extra: report.extra,
          present: report.present.map((asset) => asset.file),
        },
        null,
        2,
      ),
    )
  } else {
    console.log(`[release-assets] 版本 ${version}，产物目录 ${toPosix(relative(root, dir))}`)
    for (const asset of report.expected) {
      const state = report.missing.some((item) => item.id === asset.id) ? '缺失' : '就绪'
      console.log(`  - [${state}] ${asset.file}（${asset.kind} · ${asset.target}）`)
    }
    if (report.missing.length > 0) {
      console.log(`[release-assets] 缺失 ${report.missing.length} 个产物：`)
      for (const item of report.missing) console.log(`  - ${item.file}（${item.id}）`)
    }
    if (report.extra.length > 0) {
      console.log(`[release-assets] 多出 ${report.extra.length} 个文件：`)
      for (const item of report.extra) console.log(`  - ${item}`)
    }
  }

  if (hasFlag(argv, '--check') && !report.ok) {
    console.error('[release-assets] 产物齐全性校验失败')
    return 1
  }
  return 0
}

const isEntry = process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)
if (isEntry) {
  try {
    process.exit(runCli())
  } catch (error) {
    console.error(`[release-assets] ${error.message}`)
    process.exit(1)
  }
}
