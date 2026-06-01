import type { AppPersistedState, FileEntry, OSType, TableData, NamingSegment } from '@/types'

/** localStorage 键名 */
const STORAGE_KEY = 'formatname_state'

/** 当前数据版本 */
const DATA_VERSION = 1

/**
 * 从 localStorage 读取应用状态
 */
export function loadState(): AppPersistedState | null {
  try {
    const raw = localStorage.getItem(STORAGE_KEY)
    if (!raw) return null

    const parsed = JSON.parse(raw) as AppPersistedState

    // 版本校验
    if (parsed.version !== DATA_VERSION) {
      localStorage.removeItem(STORAGE_KEY)
      return null
    }

    return parsed
  } catch {
    return null
  }
}

/**
 * 将应用状态保存到 localStorage
 * 使用 requestIdleCallback 或 setTimeout 延迟写入，避免阻塞主线程
 */
let saveTimer: ReturnType<typeof setTimeout> | null = null

export function saveState(state: AppPersistedState): void {
  // 防抖：合并短时间内的多次写入
  if (saveTimer !== null) {
    clearTimeout(saveTimer)
  }
  saveTimer = setTimeout(() => {
    try {
      const data = JSON.stringify({ ...state, version: DATA_VERSION })
      localStorage.setItem(STORAGE_KEY, data)
    } catch (e) {
      console.error('保存状态到 localStorage 失败:', e)
    }
    saveTimer = null
  }, 300)
}

/**
 * 立即同步写入（用于页面卸载时）
 */
export function saveStateSync(state: AppPersistedState): void {
  try {
    const data = JSON.stringify({ ...state, version: DATA_VERSION })
    localStorage.setItem(STORAGE_KEY, data)
  } catch (e) {
    console.error('保存状态到 localStorage 失败:', e)
  }
}

/**
 * 清除所有已保存状态
 */
export function clearState(): void {
  localStorage.removeItem(STORAGE_KEY)
}

/**
 * 创建默认的空状态
 */
export function createDefaultState(): AppPersistedState {
  return {
    version: DATA_VERSION,
    fileEntries: [],
    osType: 'windows-ps',
    tableData: null,
    selectedKeywordIds: [],
    namingSegments: [],
    customConnectors: [],
    currentStep: 1,
    maxCompletedStep: 0,
  }
}
