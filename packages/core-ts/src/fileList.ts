/**
 * 第 4 步的文件名列表解析（规范见 spec/file-list.md §2、§3）。
 *
 * Web 端拿不到目录，只能让用户粘贴文件名列表。粘贴内容可能带路径、
 * 可能有空行、可能重复，这里统一清洗成「不含路径的文件名数组」。
 */

import { trimWhitespace } from './text'

/** 从一行文本里取文件名：去掉目录部分与首尾空白。 */
export function basenameOf(line: string): string {
  const trimmed = trimWhitespace(line)
  if (trimmed === '') return ''
  const parts = trimmed.split(/[\\/]/)
  return trimWhitespace(parts[parts.length - 1] ?? '')
}

/**
 * 解析粘贴的文件名列表：
 * - 按行拆分（LF / CR / CRLF 都算换行）；
 * - 去掉空行与首尾空白；
 * - 带路径的行只保留文件名；
 * - 重复文件名只保留第一次出现（同一目录下不可能有同名文件）。
 */
export function parseFileList(text: string): string[] {
  const seen = new Set<string>()
  const files: string[] = []
  for (const line of text.split(/\r\n|\r|\n/)) {
    const name = basenameOf(line)
    if (name === '' || seen.has(name)) continue
    seen.add(name)
    files.push(name)
  }
  return files
}

/** 取扩展名（含点，小写）。没有扩展名时返回空串。 */
export function extensionOf(fileName: string): string {
  const index = fileName.lastIndexOf('.')
  if (index <= 0) return ''
  return fileName.slice(index).toLowerCase()
}

/** 去掉扩展名，只留主名。基于 extensionOf 实现。 */
export function stripExtension(fileName: string): string {
  const extension = extensionOf(fileName)
  return extension === '' ? fileName : fileName.slice(0, fileName.length - extension.length)
}

/** 人类可读的文件大小。拿不到大小（Web 端粘贴）时返回空串。 */
export function formatBytes(bytes: number | undefined): string {
  if (bytes === undefined || Number.isNaN(bytes)) return ''
  if (bytes < 1024) return `${bytes} B`
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`
  return `${(bytes / 1024 / 1024).toFixed(1)} MB`
}
