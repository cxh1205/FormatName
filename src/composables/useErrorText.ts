/**
 * 异常 → 界面文案。
 *
 * `EngineError.message` **就是码本身**（`IO` / `NOT_FOUND` / `INVALID_INPUT` …），
 * 直接显示等于把英文码甩给用户（曾经就在底栏漏出过 `NO_ROSTER`）。
 * 所以统一走 `spec/messages/*.json` 的 `error` 段映射。
 */

import { EngineError } from '../engine/contract'
import { t } from '../i18n'
import { messageOf } from '../i18n/messages'

/** 把任意异常变成当前语言的文案。 */
export function errorText(error: unknown): string {
  if (error instanceof EngineError) return messageOf('error', error.code)
  if (error instanceof Error && error.message) return t('未知错误')
  return t('未知错误')
}
