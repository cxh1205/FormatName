/**
 * 界面用的文件名工具。
 *
 * 非法字符的**判定规则**住在 `packages/core-ts` / `crates/core`（唯一来源），
 * 这里只是把它转出给组件用，并提供展示用的格式化。
 *
 * 组件与 composables 允许 import `src/lib/ui/**`（AGENTS.md §1.1），
 * 因此不在组件里直接 import `@formatname/core-ts`。
 */

export {
  displayChar,
  findColumnIssues,
  hasIllegalChars,
  illegalCharsIn,
  illegalCharsLabel,
} from '@formatname/core-ts/filename'

export type { ColumnIssue } from '@formatname/core-ts/filename'
