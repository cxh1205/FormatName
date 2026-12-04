/**
 * 把 fmn 构建成「目标系统上的单个可执行文件」。
 *
 * 做法（Node 官方 SEA，Single Executable Application）：
 * 1. Vite 把 cli/src/index.ts 连同 papaparse / xlsx 打包成一个 CommonJS；
 * 2. `node --experimental-sea-config` 生成 SEA blob；
 * 3. 复制当前平台的 node 可执行文件，用 postject 把 blob 注入进去；
 * 4. Windows 得到 fmn.exe，macOS / Linux 得到 fmn（macOS 需要重签名）。
 *
 * 产物只有 cli/dist/fmn(.exe) 一个文件；CI 在三平台矩阵上各跑一次，
 * 就得到三份原生单文件，不依赖目标机器安装 Node。
 */

import { execFileSync } from 'node:child_process'
import { chmodSync, copyFileSync, mkdirSync, rmSync, statSync, writeFileSync } from 'node:fs'
import path from 'node:path'
import { fileURLToPath } from 'node:url'
import { build as viteBuild } from 'vite'

const cliDir = path.dirname(fileURLToPath(import.meta.url))
const root = path.resolve(cliDir, '..')
const buildDir = path.join(cliDir, '.build')
const outDir = path.join(cliDir, 'dist')
const isWindows = process.platform === 'win32'
const isMac = process.platform === 'darwin'

function cleanDir(dir, label) {
  try {
    rmSync(dir, { recursive: true, force: true, maxRetries: 5, retryDelay: 200 })
  } catch (error) {
    // Windows 下目录可能被资源管理器 / 杀毒软件短暂占用：内容通常已清空，
    // 这里不阻断构建，直接覆盖写入即可。
    console.warn(`未能完整清空 ${label}（${error instanceof Error ? error.message : String(error)}），继续写入`)
  }
}

cleanDir(buildDir, 'cli/.build/')
cleanDir(outDir, 'cli/dist/')
mkdirSync(buildDir, { recursive: true })
mkdirSync(outDir, { recursive: true })

const bundlePath = path.join(buildDir, 'fmn.cjs')
const blobPath = path.join(buildDir, 'fmn.blob')
const seaConfigPath = path.join(buildDir, 'sea-config.json')
const outputPath = path.join(outDir, isWindows ? 'fmn.exe' : 'fmn')

// 1. 打包成单文件 CommonJS（codeSplitting: false 保证 xlsx 不会拆成独立 chunk）
await viteBuild({
  configFile: path.join(cliDir, 'vite.config.ts'),
  logLevel: 'warn',
})

// 2. 生成 SEA blob
writeFileSync(
  seaConfigPath,
  JSON.stringify(
    {
      main: bundlePath,
      output: blobPath,
      disableExperimentalSEAWarning: true,
      useSnapshot: false,
      useCodeCache: false,
    },
    null,
    2,
  ),
  'utf8',
)
execFileSync(process.execPath, ['--experimental-sea-config', seaConfigPath], { stdio: 'inherit' })

// 3. 复制 node 可执行文件并注入 blob
copyFileSync(process.execPath, outputPath)
if (isMac) {
  // 注入会破坏 Node 自带签名，先移除，注入后再 ad-hoc 重签
  execFileSync('codesign', ['--remove-signature', outputPath], { stdio: 'inherit' })
}

const postjectCli = path.join(root, 'node_modules', 'postject', 'dist', 'cli.js')
const injectArgs = [
  postjectCli,
  outputPath,
  'NODE_SEA_BLOB',
  blobPath,
  '--sentinel-fuse',
  'NODE_SEA_FUSE_fce680ab2cc467b6e072b8b5df1996b2',
]
if (isMac) injectArgs.push('--macho-segment-name', 'NODE_SEA')
execFileSync(process.execPath, injectArgs, { stdio: 'inherit' })

if (isMac) {
  execFileSync('codesign', ['--sign', '-', outputPath], { stdio: 'inherit' })
}
if (!isWindows) chmodSync(outputPath, 0o755)

const sizeMb = (statSync(outputPath).size / 1024 / 1024).toFixed(1)
console.log(`fmn 单文件已生成：${path.relative(root, outputPath)}（${sizeMb} MB）`)
