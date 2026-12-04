/**
 * fmn CLI 打包。
 *
 * 产物：
 * - dist-cli/           可安装 / 可分发的目录（bin + cli-dist + skills + package.json）
 * - dist-cli/fmn-<version>.tgz   npm 安装包（`npm i -g ./fmn-<version>.tgz`）
 *
 * 说明：这里不把 node_modules 打进去——papaparse / xlsx 作为 dependencies 声明，
 * 安装时由包管理器拉取。随安装程序附带的版本，把 dist-cli/ 拷到安装目录、
 * 设好 FNM_CONFIG 指向安装目录即可（见 README 的 CLI 章节）。
 */

import { copyFileSync, cpSync, existsSync, mkdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { execFileSync } from 'node:child_process'
import path from 'node:path'

const root = process.cwd()
const out = path.join(root, 'dist-cli')
const pkg = JSON.parse(readFileSync(path.join(root, 'package.json'), 'utf8'))
const version = pkg.version

if (!existsSync(path.join(root, 'cli-dist', 'cli', 'index.js'))) {
  console.error('没有找到 cli-dist/cli/index.js，请先运行 pnpm build:cli')
  process.exit(1)
}

rmSync(out, { recursive: true, force: true })
mkdirSync(out, { recursive: true })

// 目录结构
cpSync(path.join(root, 'cli-dist'), path.join(out, 'cli-dist'), { recursive: true })
mkdirSync(path.join(out, 'bin'), { recursive: true })
copyFileSync(path.join(root, 'bin', 'fmn.js'), path.join(out, 'bin', 'fmn.js'))
mkdirSync(path.join(out, 'skills', 'fmn'), { recursive: true })
copyFileSync(path.join(root, 'skills', 'fmn', 'SKILL.md'), path.join(out, 'skills', 'fmn', 'SKILL.md'))

// 独立包清单（name 用 fmn，安装后得到 fmn 命令）
const manifest = {
  name: 'fmn',
  version,
  description: 'FormatName 命令行工具：六步批量重命名（匹配 / 命名 / 计划与 GUI 同源）',
  type: 'module',
  license: 'MIT',
  bin: { fmn: 'bin/fmn.js' },
  dependencies: {
    papaparse: pkg.dependencies.papaparse,
    xlsx: pkg.dependencies.xlsx,
  },
  files: ['bin', 'cli-dist', 'skills'],
}
writeFileSync(path.join(out, 'package.json'), JSON.stringify(manifest, null, 2) + '\n', 'utf8')

// Windows / POSIX 快捷脚本（免全局安装直接 `./fmn` / `fmn.cmd`）
writeFileSync(
  path.join(out, 'fmn'),
  '#!/usr/bin/env sh\nDIR="$(cd "$(dirname "$0")" && pwd)"\nexec node "$DIR/bin/fmn.js" "$@"\n',
  { mode: 0o755 },
)
writeFileSync(path.join(out, 'fmn.cmd'), '@echo off\r\nnode "%~dp0bin\\fmn.js" %*\r\n', 'utf8')

writeFileSync(
  path.join(out, 'README.md'),
  `# fmn ${version}

FormatName 命令行工具。安装：

- 全局：\`npm i -g ./fmn-${version}.tgz\`（或 \`pnpm add -g ./fmn-${version}.tgz\`）
- 免安装：直接运行本目录的 \`./fmn\`（POSIX）或 \`fmn.cmd\`（Windows）

运行 \`fmn help\` 查看命令；\`fmn skill show\` 输出供 AI 使用的 skill。
配置默认在用户目录，\`fmn config\` 查看路径。
`,
  'utf8',
)

// 生成 npm 安装包
try {
  execFileSync('npm', ['pack', '--pack-destination', out], { cwd: out, stdio: 'inherit' })
} catch {
  console.warn('npm pack 失败（可能未安装 npm）；dist-cli/ 目录仍可直接使用。')
}

console.log('打包完成：' + out)
