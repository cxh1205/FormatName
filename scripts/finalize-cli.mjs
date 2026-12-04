/**
 * CLI 构建收尾：
 * 1. tsc 已经把 src/cli 编译成 CommonJS 到 cli-dist/；
 * 2. 在 cli-dist 里放一个 package.json，把该目录标成 CommonJS，
 *    这样 Node 会按 CJS 加载 cli-dist/**​/*.js（根目录是 "type": "module"）。
 */

import { writeFileSync } from 'node:fs'

writeFileSync('cli-dist/package.json', JSON.stringify({ type: 'commonjs' }, null, 2) + '\n', 'utf8')
console.log('cli-dist/package.json written')
