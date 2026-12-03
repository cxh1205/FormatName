import { computed, ref } from 'vue'
import { fileSourceCapability, listFiles, pickFolder } from '../lib/backend'
import { formatBytes, parseFileList } from '../lib/fileList'
import type { FileSourceMode } from '../lib/types'
import { useWorkflow } from './useWorkflow'

/** 粘贴框的草稿：用户输入时先不写状态，点「解析」才提交。 */
const draftText = ref('')

const error = ref<string | null>(null)
const busy = ref(false)

/** 桌面端的文件体积，按文件名索引，仅用于展示。 */
const sizes = ref<Record<string, number | undefined>>({})

function messageOf(error: unknown): string {
  return error instanceof Error ? error.message : String(error)
}

/**
 * 第 4 步：获取文件名列表。
 *
 * 桌面端选择文件夹后调用 Rust 的 list_files；网页端只能粘贴（或上传 .txt），
 * 这是浏览器的硬限制，两种形态产出同一个 entries 数组。
 */
export function useFileSource() {
  const { state, setFileSource } = useWorkflow()

  /** 能力由 backend 判定，composable 与组件不再自行判断运行环境。 */
  const capability = fileSourceCapability()
  const desktop = capability === 'folder'
  const mode = computed<FileSourceMode>(() => state.fileSource.mode)
  const entries = computed<string[]>(() => state.fileSource.entries)
  const folderPath = computed(() => state.fileSource.folderPath ?? '')
  const hasEntries = computed(() => entries.value.length > 0)

  /** 粘贴内容：优先显示草稿，其次显示已持久化的原文（刷新后恢复）。 */
  const pastedText = computed<string>({
    get: () => (draftText.value !== '' ? draftText.value : (state.fileSource.pastedText ?? '')),
    set: (value) => {
      draftText.value = value
    },
  })

  const totalSize = computed(() =>
    entries.value.reduce((sum, name) => sum + (sizes.value[name] ?? 0), 0),
  )

  const sizeLabel = computed(() => formatBytes(hasEntries.value ? totalSize.value : undefined))

  function sizeOf(name: string): string {
    return formatBytes(sizes.value[name])
  }

  /** 重新列目录。桌面的「刷新」与选择文件夹都走这里。 */
  async function refresh(folder = state.fileSource.folderPath): Promise<void> {
    if (!folder) {
      error.value = '还没有选择文件夹'
      return
    }
    const files = await listFiles(folder)
    const map: Record<string, number | undefined> = {}
    for (const file of files) map[file.name] = file.size
    sizes.value = map
    error.value = null
    setFileSource({ mode: 'folder', folderPath: folder, entries: files.map((file) => file.name) })
  }

  /** 选择作业文件夹（仅桌面端）。 */
  async function chooseFolder(): Promise<void> {
    busy.value = true
    error.value = null
    try {
      const folder = await pickFolder()
      if (!folder) return
      await refresh(folder)
    } catch (err) {
      error.value = `选择文件夹失败：${messageOf(err)}`
    } finally {
      busy.value = false
    }
  }

  /**
   * 手动输入文件夹路径。
   * 直接调用 list_files 校验：不存在、不是目录、无权限都会把后端错误转成提示。
   */
  async function applyFolderPath(path: string): Promise<boolean> {
    const trimmed = path.trim()
    if (trimmed === '') {
      error.value = '请输入文件夹路径'
      return false
    }
    busy.value = true
    error.value = null
    try {
      await refresh(trimmed)
      return true
    } catch (err) {
      error.value = `无法使用该文件夹：${messageOf(err)}`
      return false
    } finally {
      busy.value = false
    }
  }

  /** 桌面端重新读取当前文件夹。 */
  async function reload(): Promise<void> {
    if (!folderPath.value) {
      await chooseFolder()
      return
    }
    busy.value = true
    try {
      await refresh()
    } catch (err) {
      error.value = `读取目录失败：${messageOf(err)}`
    } finally {
      busy.value = false
    }
  }

  /** 解析粘贴的文件名列表（Web 的主路径）。 */
  function loadPasted(text: string): boolean {
    const parsed = parseFileList(text)
    if (parsed.length === 0) {
      error.value = '没有解析到文件名，请每行粘贴一个'
      return false
    }
    error.value = null
    draftText.value = text
    sizes.value = {}
    setFileSource({ mode: 'pasted-list', pastedText: text, entries: parsed })
    return true
  }

  /** 上传 .txt 作为粘贴的替代入口。 */
  async function loadTxtFile(file: File): Promise<boolean> {
    try {
      return loadPasted(await file.text())
    } catch (err) {
      error.value = `读取文件失败：${messageOf(err)}`
      return false
    }
  }

  /** 清空文件来源；映射随之重置。 */
  function clear(): void {
    draftText.value = ''
    sizes.value = {}
    error.value = null
    setFileSource({ mode: 'pasted-list', entries: [] })
  }

  return {
    desktop,
    mode,
    entries,
    folderPath,
    pastedText,
    hasEntries,
    sizeLabel,
    error,
    busy,
    sizeOf,
    chooseFolder,
    applyFolderPath,
    reload,
    refresh,
    loadPasted,
    loadTxtFile,
    clear,
  }
}
