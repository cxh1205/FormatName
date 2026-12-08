/**
 * 界面用的 shell 工具。
 *
 * 分工：
 * - **规则**（命令怎么生成）住在 `packages/core-ts` / `crates/core`；
 * - **展示**（菜单分组、标签、终端引导步骤）住在这里。
 *
 * 组件与 composables 允许 import `src/lib/ui/**`（AGENTS.md §1.1），
 * 因此这里对领域实现做一层转出，避免组件直接依赖 `@formatname/core-ts`。
 */

export {
  defaultShellFor,
  generateListCommands,
  generateRenameCommands,
  isShellKind,
} from '@formatname/core-ts/shell'

export type {
  ShellGroup,
  ShellKind,
  ShellOption,
  TerminalGuide,
} from '@formatname/core-ts/shell'

export { shellGroups, shellLabel, terminalGuide } from '@formatname/core-ts/shell'
