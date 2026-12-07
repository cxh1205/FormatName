/**
 * 核心错误码。
 *
 * 核心不产出文案，只产出码；外壳（前端 / CLI）按 spec/messages/*.json 映射。
 * 两端的错误码集合必须一致。
 */

/** 核心可能返回的错误码。与 src/engine/contract.ts 的 EngineErrorCode 保持一致。 */
export type CoreErrorCode =
  | 'UNSUPPORTED'
  | 'INVALID_INPUT'
  | 'PARSE_FAILED'
  | 'NOT_FOUND'
  | 'CONFLICT'
  | 'LOCKED'
  | 'IO'
  | 'INTERNAL'

/** 带错误码的异常。message 就是码本身，不含任何界面文案。 */
export class CoreError extends Error {
  readonly code: CoreErrorCode

  constructor(code: CoreErrorCode) {
    super(code)
    this.name = 'CoreError'
    this.code = code
  }
}
