/** 复制文本到剪贴板。非安全上下文（http）下退回 execCommand。 */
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
  if (!ok) throw new Error('浏览器拒绝了复制请求')
  return true
}
