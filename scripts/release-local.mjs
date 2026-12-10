/**
 * 本地演练整条发布流水线（不联网、不推送 Release）。
 *
 * 流程：
 * 1. 构建 CLI（`cargo build --release -p fmn`）→ 复制成发布名放进 `artifacts/cli/`；
 * 2. 桌面端产物本地造不出来（需要各平台的打包环境），明确报告缺哪些；
 * 3. 组装 `artifacts/`，写 `manifest.json`；
 * 4. 跑一遍齐全性校验并打印结果。
 *
 * 网页版是在线站点，不作为发布附件，因此这里不产出网页版静态包。
 *
 * 产物名全部来自 `spec/release-assets.json`，版本来自 `package.json.version`。
 *
 * 用法：node scripts/release-local.mjs [--dir artifacts] [--skip-build] [--skip-cli] [--strict]
 */

import { spawnSync } from 'node:child_process'
import { join, relative, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import { flagValue, hasFlag } from './lib/common.mjs'
import {
  DEFAULT_ARTIFACT_DIR,
  DEFAULT_SOURCE_ROOTS,
  expectedAssets,
  loadSpec,
  readVersion,
  repoRoot,
  resolveSourcePath,
  stageAsset,
  toPosix,
  verifyArtifacts,
  writeManifest,
} from './release-assets.mjs'

/** 当前宿主对应的平台名（与 spec 里的 platform 字段一致）。 */
export function hostPlatform() {
  const platform = process.platform === 'win32' ? 'windows' : process.platform === 'darwin' ? 'macos' : 'linux'
  const arch = process.arch === 'x64' ? 'x86_64' : process.arch === 'arm64' ? 'aarch64' : process.arch
  return { platform, arch }
}

/** 跑一条构建命令。 */
export function runCommand(command, args, { cwd, label }) {
  console.log(`[release-local] ${label}：${command} ${args.join(' ')}`)
  const result = spawnSync(command, args, {
    cwd,
    stdio: 'inherit',
    shell: process.platform === 'win32',
  })
  if (result.error) {
    console.error(`[release-local] ${label} 失败：${result.error.message}`)
    return false
  }
  if (result.status !== 0) {
    console.error(`[release-local] ${label} 失败（退出码 ${result.status}）`)
    return false
  }
  return true
}

/** CLI 入口。 */
export function runCli(argv = process.argv.slice(2)) {
  if (hasFlag(argv, '--help') || hasFlag(argv, '-h')) {
    console.log(
      [
        '用法：node scripts/release-local.mjs [--dir artifacts] [--skip-build] [--skip-cli] [--strict]',
        '',
        '选项：',
        '  --dir <目录>      产物目录（默认 artifacts）',
        '  --skip-build      不执行构建，只对已有目录做校验与清单生成',
        '  --skip-cli        跳过 CLI 构建',
        '  --strict          产物不齐时以非 0 退出码结束',
        '  --help            显示本帮助',
      ].join('\n'),
    )
    return 0
  }

  const root = repoRoot()
  const dir = resolve(root, flagValue(argv, '--dir') || DEFAULT_ARTIFACT_DIR)
  const version = readVersion(root)
  const spec = loadSpec(root)
  const expected = expectedAssets({ spec, version })
  const skipBuild = hasFlag(argv, '--skip-build')
  const skipCli = hasFlag(argv, '--skip-cli')
  const host = hostPlatform()
  const built = []

  if (!skipBuild) {
    // 1. 当前平台的独立 CLI
    const cli = expected.find((asset) => asset.kind === 'cli' && asset.platform === host.platform && asset.arch === host.arch)
    if (cli && !skipCli) {
      const ok = runCommand('cargo', ['build', '--release', '-p', 'fmn'], { cwd: root, label: '构建 fmn' })
      const source = resolveSourcePath({ from: cli.from, roots: DEFAULT_SOURCE_ROOTS })
      if (ok && source) {
        stageAsset({ dir, asset: cli, source })
        built.push(cli.id)
        console.log(`[release-local] 已生成 ${toPosix(relative(root, join(dir, cli.path)))}`)
      } else {
        console.error('[release-local] 未找到 fmn 构建产物，跳过 CLI 产物')
      }
    }
  } else {
    console.log('[release-local] 已跳过构建（--skip-build）')
  }

  // 2. 桌面端产物：本地造不出来
  const localOnly = new Set([...built])
  const notLocal = expected.filter((asset) => !localOnly.has(asset.id))
  const desktopMissing = notLocal.filter((asset) => asset.kind.startsWith('desktop-'))
  const cliMissing = notLocal.filter((asset) => asset.kind === 'cli')

  // 3. 清单
  const { manifest } = writeManifest({ dir, version, spec })
  console.log(`[release-local] 已写入 manifest.json（${manifest.assets.length} 个产物）`)

  // 4. 齐全性校验
  const report = verifyArtifacts({ dir, version, spec })
  console.log(`[release-local] 产物目录：${toPosix(relative(root, dir))}（版本 ${version}）`)
  for (const asset of expected) {
    const missing = report.missing.some((item) => item.id === asset.id)
    console.log(`  - [${missing ? '缺失' : '就绪'}] ${asset.file}（${asset.kind} · ${asset.target}）`)
  }
  if (report.extra.length > 0) {
    console.log(`[release-local] 多出 ${report.extra.length} 个文件：`)
    for (const item of report.extra) console.log(`  - ${item}`)
  }

  console.log('')
  console.log('[release-local] 本地环境造不出来的产物（需要各平台打包环境或对应架构的构建机）：')
  if (desktopMissing.length === 0 && cliMissing.length === 0) {
    console.log('  - （无）')
  }
  for (const asset of desktopMissing) {
    console.log(`  - ${asset.file}（${asset.kind} · ${asset.target}）`)
  }
  for (const asset of cliMissing) {
    console.log(`  - ${asset.file}（${asset.kind} · ${asset.target}）`)
  }
  if (desktopMissing.length > 0) {
    console.log('[release-local] 桌面端安装包与免安装版需要在 Windows / macOS / Linux 上分别执行 `pnpm tauri build`。')
  }

  if (hasFlag(argv, '--strict') && !report.ok) {
    console.error('[release-local] 产物齐全性校验失败')
    return 1
  }
  return 0
}

const isEntry = process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)
if (isEntry) {
  try {
    process.exit(runCli())
  } catch (error) {
    console.error(`[release-local] ${error.message}`)
    process.exit(1)
  }
}
