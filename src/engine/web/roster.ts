/**
 * 网页端的花名册解析（薄适配层）。
 *
 * 规则一律来自 `packages/core-ts`（`roster.ts` / `xlsx.ts`），这里只做三件事：
 * 1. 把「文件字节 / 粘贴文本 / 二维矩阵」三种输入形态翻译成核心认识的形态；
 * 2. 决定花名册来源标记（`xlsx` / `csv` / `clipboard-text`）；
 * 3. 把核心抛出的 `CoreError` 翻译成契约里的 `EngineError`。
 *
 * 契约：`src/engine/contract.ts`；规范：`spec/roster-normalization.md`。
 *
 * 约束（AGENTS.md §1.11）：网页端**不保留第二份 TS 规则实现**，
 * 「.txt 不是花名册来源」「首行即表头」等规则都直接沿用核心。
 */

import { CoreError } from '@formatname/core-ts/errors'
import {
  detectDelimiter,
  parseDelimitedText,
  rosterFileKind,
  rosterSourceOf,
  tableToRoster,
} from '@formatname/core-ts/roster'
import type { RosterData, RosterSource } from '@formatname/core-ts/types'
import { rosterFromWorkbook } from '@formatname/core-ts/xlsx'

import { EngineError, type EngineErrorCode } from '../contract'

/**
 * 花名册文件的大小上限：与桌面端 IPC 一致（32 MB），超限按 `INVALID_INPUT` 处理。
 * 网页端没有 IPC 的 base64 膨胀，但上限保持一致，避免超大文件拖垮浏览器。
 */
export const MAX_ROSTER_BYTES = 32 * 1024 * 1024

/** 文本花名册的输入形态。 */
export interface RosterTextInput {
  text: string
  /** 分隔符；`null` / `undefined` / 空串表示自动探测。 */
  delimiter?: string | null
  hasHeader: boolean
  /** 文件名：给出时按扩展名决定来源标记（`.csv` → csv，其余 → 纯文本粘贴）。 */
  fileName?: string
}

/** 文件花名册的输入形态。 */
export interface RosterFileInput {
  name: string
  mime: string
  bytes: Uint8Array
}

/** 矩阵花名册的输入形态。 */
export interface RosterTableInput {
  matrix: string[][]
  hasHeader: boolean
  source: RosterSource
}

/**
 * 把核心异常翻译成契约异常。
 *
 * `CoreError` 保留自己的错误码；其它异常（SheetJS 解析失败等）一律按 `PARSE_FAILED` 处理。
 */
function toEngineError(error: unknown): EngineError {
  if (error instanceof EngineError) return error
  if (error instanceof CoreError) {
    const code: EngineErrorCode = error.code === 'INVALID_INPUT' ? 'INVALID_INPUT' : 'PARSE_FAILED'
    return new EngineError(code, { reason: error.code })
  }
  return new EngineError('PARSE_FAILED', {
    reason: error instanceof Error ? error.message : String(error),
  })
}

/**
 * 严格 UTF-8 解码：非法字节直接报错，不静默替换成 U+FFFD。
 *
 * 宁可报「解析失败」，也不要让 GBK 之类的文件变成满屏乱码后生成错误的名字。
 */
function decodeUtf8(bytes: Uint8Array): string {
  try {
    return new TextDecoder('utf-8', { fatal: true }).decode(bytes)
  } catch {
    throw new EngineError('PARSE_FAILED', { reason: 'NOT_UTF8' })
  }
}

/** 取出字节数组自己的那段 ArrayBuffer（视图可能是更大缓冲区的一部分）。 */
function toArrayBuffer(bytes: Uint8Array): ArrayBuffer {
  return bytes.slice().buffer
}

/**
 * 解析花名册文件：按扩展名 / MIME 分派。
 *
 * - 工作簿（`.xlsx` / `.xls` / `.xlsm`）→ `rosterFromWorkbook`，固定按「首行是表头」处理；
 * - 表格文本（`.csv` / `.tsv`）→ 分隔文本解析，来源标记按扩展名决定；
 * - 其它（`.txt` 等）→ `INVALID_INPUT`（`.txt` 不是表格，不能当花名册）。
 */
export async function parseRosterFile(input: RosterFileInput): Promise<RosterData | null> {
  const kind = rosterFileKind(input.name, input.mime)
  if (kind === null) {
    throw new EngineError('INVALID_INPUT', { reason: 'UNSUPPORTED_FILE', name: input.name })
  }
  if (input.bytes.byteLength > MAX_ROSTER_BYTES) {
    throw new EngineError('INVALID_INPUT', { reason: 'TOO_LARGE', size: input.bytes.byteLength })
  }

  if (kind === 'xlsx') {
    try {
      return await rosterFromWorkbook(toArrayBuffer(input.bytes), { hasHeader: true })
    } catch (error) {
      throw toEngineError(error)
    }
  }

  return parseRosterText({
    text: decodeUtf8(input.bytes),
    delimiter: null,
    hasHeader: true,
    fileName: input.name,
  })
}

/**
 * 解析分隔文本（粘贴的表格、CSV 文件内容）。
 *
 * 分隔符为空时自动探测；来源标记：有文件名按扩展名决定（`.csv` → csv），没有则按纯文本粘贴。
 */
export function parseRosterText(input: RosterTextInput): RosterData | null {
  const delimiter =
    input.delimiter === null || input.delimiter === undefined || input.delimiter === ''
      ? detectDelimiter(input.text)
      : input.delimiter
  const source: RosterSource = input.fileName ? rosterSourceOf(input.fileName) : 'clipboard-text'
  const matrix = parseDelimitedText(input.text, delimiter)
  return tableToRoster(matrix, input.hasHeader, source)
}

/**
 * 解析二维矩阵（剪贴板 HTML 展平后的结果，或外部直接传入）。
 */
export function parseRosterTable(input: RosterTableInput): RosterData | null {
  return tableToRoster(input.matrix, input.hasHeader, input.source)
}
