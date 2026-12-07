/**
 * 两端一致性总入口：跑 TS 与 Rust 的夹具测试，再做 case 覆盖校验。
 *
 * 用法：pnpm parity
 */

import { spawnSync } from 'node:child_process'
import { join } from 'node:path'

const root = process.cwd()
const isWindows = process.platform === 'win32'

function run(command, args, label) {
  console.log(`\n> ${label}: ${command} ${args.join(' ')}`)
  const result = spawnSync(command, args, {
    cwd: root,
    stdio: 'inherit',
    shell: isWindows,
  })
  if (result.status !== 0) {
    console.error(`[parity] ${label} 失败（退出码 ${result.status}）`)
    process.exit(result.status ?? 1)
  }
}

run('cargo', ['test', '-p', 'formatname-core'], 'Rust 一致性测试')
run('pnpm', ['exec', 'vitest', 'run', 'packages/core-ts/src/__tests__/conformance'], 'TypeScript 一致性测试')
run('node', [join('scripts', 'check-parity.mjs')], 'case 覆盖检查')
console.log('\n[parity] 两端一致性通过')
