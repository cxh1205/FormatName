import { describe, expect, it } from 'vitest'
import { execFileSync } from 'node:child_process'
import { existsSync, rmSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import { repoRoot } from '../release-assets.mjs'

const root = repoRoot()

function runCheck(): { ok: boolean; problems: string[] } {
  try {
    const output = execFileSync(process.execPath, ['scripts/check-i18n.mjs', '--json'], {
      cwd: root,
      encoding: 'utf8',
    })
    return JSON.parse(output)
  } catch (error) {
    // 发现问题时脚本以退出码 1 结束，结果在 stdout 里。
    const stdout = (error as { stdout?: string }).stdout
    if (!stdout) throw error
    return JSON.parse(stdout)
  }
}

describe('国际化检查脚本', () => {
  it('仓库当前状态通过检查', () => {
    const result = runCheck()
    expect(result.problems).toEqual([])
    expect(result.ok).toBe(true)
  })

  it('裸码与未翻译文案都会被拦下来', () => {
    // 放一份人造的界面文件进去，验证规则本身有效：
    // 码交给 t()、中文没走 t()，两条都要报出来。
    const sample = join(root, 'src', 'components', '__i18n-sample.ts')
    writeFileSync(
      sample,
      ["import { t } from '../i18n'", 'export const chip = t(blockReason)', "export const hint = '这段中文没有走 t()'"].join(
        '\n',
      ),
      'utf8',
    )
    try {
      const result = runCheck()
      expect(result.ok).toBe(false)
      expect(result.problems.join('\n')).toContain('t(blockReason)')
      expect(result.problems.join('\n')).toContain('这段中文没有走 t()')
    } finally {
      if (existsSync(sample)) rmSync(sample, { force: true })
    }
  })
})
