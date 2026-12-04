/**
 * 内置 skill 原文。
 *
 * 唯一来源是仓库根目录的 skills/fmn/SKILL.md；Vite 的 `?raw` 在打包时把它内联，
 * 避免 CLI 与文档两处维护、格式漂移。
 */

import fs from 'node:fs'
import path from 'node:path'
import SKILL_MD from '../../skills/fmn/SKILL.md?raw'

export { SKILL_MD }

export function installSkill(dest: string): string {
  const target = path.join(path.resolve(dest), 'SKILL.md')
  fs.mkdirSync(path.dirname(target), { recursive: true })
  fs.writeFileSync(target, SKILL_MD, 'utf8')
  return target
}
