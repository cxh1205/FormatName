import { describe, expect, it } from 'vitest'
import { SKILL_MD } from '../skill'

describe('fmn skill', () => {
  it('SKILL.md 使用标准 frontmatter，并与命令文档同源', () => {
    expect(SKILL_MD.startsWith('---\n')).toBe(true)
    expect(SKILL_MD).toContain('name: fmn')
    expect(SKILL_MD).toMatch(/^description: .+/m)
    expect(SKILL_MD).toContain('fmn status')
  })
})
