/**
 * `scripts/check-size.mjs` 的测试。
 *
 * 重点覆盖一条真实踩过的坑：Git Bash 的 `[ -f fmn ]` 会自动命中 `fmn.exe`，
 * 而 Node 的 `existsSync` 不会。脚本必须自己补 `.exe` 后缀，
 * 否则「在 shell 里判断、再把路径传给脚本」的写法会在 Windows runner 上找不到二进制。
 */

import { execFileSync } from 'node:child_process'
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { describe, expect, it } from 'vitest'

const script = join(process.cwd(), 'scripts', 'check-size.mjs')

/** 跑一次 check-size，返回 { code, stdout }。 */
function run(args: string[], cwd = process.cwd()): { code: number; stdout: string } {
  try {
    const stdout = execFileSync(process.execPath, [script, ...args], {
      encoding: 'utf8',
      cwd,
      stdio: ['ignore', 'pipe', 'pipe'],
    })
    return { code: 0, stdout }
  } catch (error) {
    const stdout = `${error.stdout ?? ''}${error.stderr ?? ''}`
    return { code: typeof error.status === 'number' ? error.status : 1, stdout }
  }
}

describe('check-size', () => {
  it('找不到二进制时退出码为 1', () => {
    // 必须在一个空目录里跑：脚本在 `--bin` 没命中时会退回仓库里的
    // `target/release/fmn`，而它可能真的存在（本地跑过 cargo build --release 之后）。
    const dir = mkdtempSync(join(tmpdir(), 'formatname-size-'))
    try {
      const result = run(['--bin', join(dir, 'fmn')], dir)
      expect(result.code).toBe(1)
      expect(result.stdout).toContain('找不到 fmn 二进制')
    } finally {
      rmSync(dir, { recursive: true, force: true })
    }
  })

  it('超过预算时退出码为 1', () => {
    const dir = mkdtempSync(join(tmpdir(), 'formatname-size-'))
    try {
      const big = join(dir, 'fmn')
      // 造一个超过 1 MB 的「二进制」（预算设成 1 MB）。
      writeFileSync(big, Buffer.alloc(2 * 1024 * 1024))
      const result = run(['--bin', big, '--limit', '1'])
      expect(result.code).toBe(1)
      expect(result.stdout).toContain('超过预算')
    } finally {
      rmSync(dir, { recursive: true, force: true })
    }
  })

  it('在预算内时退出码为 0', () => {
    const dir = mkdtempSync(join(tmpdir(), 'formatname-size-'))
    try {
      const small = join(dir, 'fmn')
      writeFileSync(small, Buffer.alloc(1024))
      const result = run(['--bin', small, '--limit', '8'])
      expect(result.code).toBe(0)
      expect(result.stdout).toContain('[check-size] 通过')
    } finally {
      rmSync(dir, { recursive: true, force: true })
    }
  })

  it('没有 .exe 后缀时也会命中同名带后缀的文件', () => {
    const dir = mkdtempSync(join(tmpdir(), 'formatname-size-'))
    try {
      const binary = join(dir, 'fmn.exe')
      writeFileSync(binary, Buffer.alloc(1024))
      // 传不带后缀的路径：Git Bash 的 `-f` 就是这么命中的，脚本要跟它一致。
      const result = run(['--bin', join(dir, 'fmn'), '--limit', '8'])
      expect(result.code).toBe(0)
      expect(result.stdout).toContain('通过')
    } finally {
      rmSync(dir, { recursive: true, force: true })
    }
  })
})
