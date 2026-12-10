/// <reference types="vite/client" />

/**
 * 应用版本号。
 *
 * 构建时由 Vite 的 `define` 注入（唯一来源 `package.json.version`，见 AGENTS.md §6），
 * 因此界面里不需要（也不允许）硬编码版本号。
 */
declare const __APP_VERSION__: string
