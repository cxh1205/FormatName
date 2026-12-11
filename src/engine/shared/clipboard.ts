/** 复制文本到剪贴板。非安全上下文（http）下退回 execCommand。 */
import { EngineError } from '../contract'

export async function copyText(text: string): Promise<boolean> {
  if (text === '') return false
  if (typeof navigator !== 'undefined' && navigator.clipboard?.writeText) {
    await navigator.clipboard.writeText(text)
    return true
  }
  if (typeof document === 'undefined') return false

  const helper = document.createElement('textarea')
  helper.value = text
  helper.setAttribute('readonly', '')
  helper.style.position = 'fixed'
  helper.style.opacity = '0'
  document.body.appendChild(helper)
  helper.select()
  const ok = document.execCommand('copy')
  document.body.removeChild(helper)
  // 引擎层只给码，文案由外壳按语言映射。
  if (!ok) throw new EngineError('IO')
  return true
}
