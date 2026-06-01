import { defineStore } from 'pinia'
import { ref, computed, watch } from 'vue'
import type {
  FileEntry,
  OSType,
  TableData,
  TableColumn,
  NamingSegment,
  StepStatus,
  StepInfo,
  AppPersistedState,
} from '@/types'
import { parseFileNames, detectOS } from '@/utils/fileParser'
import { analyzeColumns, getDefaultSelectedColumns, sortByPriority } from '@/utils/keywordAnalyzer'
import { buildAllFileNames, detectConflicts, matchFilesToRows } from '@/utils/nameBuilder'
import { loadState, saveState, saveStateSync, clearState, createDefaultState } from '@/utils/storage'

/* ==================== 步骤定义 ==================== */

const STEP_DEFS: Omit<StepInfo, 'status'>[] = [
  { id: 1, name: '获取文件名', path: '/step1', routePath: 'A', prerequisites: [] },
  { id: 2, name: '导入表格信息', path: '/step2', routePath: 'B', prerequisites: [] },
  { id: 3, name: '选取关键词', path: '/step3', routePath: 'B', prerequisites: [2] },
  { id: 4, name: '构建文件名', path: '/step4', routePath: 'B', prerequisites: [3] },
  { id: 5, name: '完成重命名', path: '/step5', routePath: 'A', prerequisites: [1, 2, 3, 4] },
]

/* ==================== Store ==================== */

export const useWorkflowStore = defineStore('workflow', () => {
  /* ---- 状态 ---- */
  const fileEntries = ref<FileEntry[]>([])
  const osType = ref<OSType>('windows-ps')
  const tableData = ref<TableData | null>(null)
  const selectedKeywordIds = ref<string[]>([])
  const keywordsConfirmed = ref(false)
  const namingSegments = ref<NamingSegment[]>([])
  const customConnectors = ref<string[]>([])
  const currentStep = ref(1)
  /** 用户已显式「完成」过的最高步骤（用于 Completed 状态判定） */
  const maxCompletedStep = ref(0)

  /* ---- 指纹（变更检测） ---- */
  const fileNamesFp = ref('')
  const tableDataFp = ref('')
  const keywordsFp = ref('')
  const namingFp = ref('')

  /* ==================== 计算属性 ==================== */

  const steps = computed<StepInfo[]>(() =>
    STEP_DEFS.map((s) => ({ ...s, status: getStepStatus(s.id) })),
  )

  const routeASteps = computed(() => steps.value.filter((s) => s.routePath === 'A'))
  const routeBSteps = computed(() => steps.value.filter((s) => s.routePath === 'B'))

  /* ---- 路径完成状态 ---- */
  const hasFileNames = computed(() => fileEntries.value.length > 0)
  const hasTableData = computed(() => tableData.value !== null && tableData.value.rowCount > 0)
  const hasKeywords = computed(() => keywordsConfirmed.value)
  const hasNamingRules = computed(() => namingSegments.value.length > 0)

  /** 路径 A 是否完成 */
  const pathAComplete = computed(() => hasFileNames.value)
  /** 路径 B 是否全部完成 */
  const pathBComplete = computed(() => hasTableData.value && hasKeywords.value && hasNamingRules.value)
  /** 步骤5是否可解锁 */
  const step5Unlocked = computed(() => pathAComplete.value && pathBComplete.value)

  /* ---- 导航动态提示 ---- */
  const statusHint = computed<string>(() => {
    if (step5Unlocked.value && currentStep.value === 5) return '全部准备就绪，可以执行重命名'
    if (step5Unlocked.value) return '所有步骤已完成，可进入步骤5执行重命名'
    if (!hasFileNames.value) return '请先在步骤1中获取文件名列表'
    if (!hasTableData.value) return '请先在步骤2中导入表格数据'
    if (!hasKeywords.value) return '请先在步骤3中选取关键词'
    if (!hasNamingRules.value) return '请先在步骤4中构建文件名规则'
    return ''
  })

  const keywordColumns = computed(() => {
    if (!tableData.value) return []
    return tableData.value.columns.filter((c) => selectedKeywordIds.value.includes(c.id))
  })

  const columnAnalyses = computed(() => {
    if (!tableData.value || tableData.value.columns.length === 0) return []
    return analyzeColumns(tableData.value.columns)
  })

  const stats = computed(() => {
    const entries = fileEntries.value
    return {
      total: entries.length,
      ready: entries.filter((e) => e.status === 'ready' && e.newName).length,
      manual: entries.filter((e) => e.status === 'manual' || e.status === 'conflict').length,
      skipped: entries.filter((e) => e.status === 'skipped').length,
    }
  })

  /** 可按 ID 访问的最远步骤（非锁定判定用） */
  const maxAccessibleStep = computed(() => {
    // 步骤1和2始终可访问
    let max = 2
    if (hasFileNames.value) max = Math.max(max, 1)
    if (hasTableData.value) max = Math.max(max, 3)
    if (hasKeywords.value) max = Math.max(max, 4)
    if (hasNamingRules.value) max = Math.max(max, 4)
    if (step5Unlocked.value) max = Math.max(max, 5)
    return max
  })

  /* ==================== 步骤状态判定 ==================== */

  function getStepStatus(stepId: number): StepStatus {
    if (stepId === currentStep.value) return 'current'

    // 显式锁定条件
    if (stepId === 5 && !step5Unlocked.value) return 'locked'
    if (stepId === 3 && !hasTableData.value) return 'locked'
    if (stepId === 4 && !hasKeywords.value) return 'locked'

    // 已完成（用户曾显式推进到此步骤之后）
    if (stepId <= maxCompletedStep.value) return 'completed'

    // 可访问但未完成
    if (stepId <= maxAccessibleStep.value) return 'available'

    return 'locked'
  }

  function canAccessStep(stepId: number): boolean {
    return getStepStatus(stepId) !== 'locked'
  }

  /** 导航到步骤；若步骤尚未解锁则返回 false */
  function navigateToStep(stepId: number): boolean {
    if (!canAccessStep(stepId)) return false
    currentStep.value = stepId
    if (stepId > maxCompletedStep.value) {
      maxCompletedStep.value = stepId
    }
    return true
  }

  /* ==================== 步骤数据设置 ==================== */

  /** 步骤1：设置文件名 */
  function setFileNames(rawText: string): void {
    const entries = parseFileNames(rawText)
    const fp = JSON.stringify(entries.map((e) => e.originalName))
    if (fp === fileNamesFp.value && fileEntries.value.length > 0) {
      if (maxCompletedStep.value < 1) maxCompletedStep.value = 1
      return
    }
    fileNamesFp.value = fp
    fileEntries.value = entries
    invalidateAfterStep(1)
    if (maxCompletedStep.value < 1) maxCompletedStep.value = 1
  }

  /** 步骤2：设置表格数据 */
  function setTableData(data: TableData): void {
    const fp = JSON.stringify({
      cols: data.columns.map((c) => c.name),
      len: data.rows.length,
    })
    if (fp === tableDataFp.value && tableData.value !== null) {
      if (maxCompletedStep.value < 2) maxCompletedStep.value = 2
      return
    }
    tableDataFp.value = fp
    invalidateAfterStep(2)
    tableData.value = data
    // 自动推荐默认选中列（仅建议，不确认步骤3）
    const analyses = analyzeColumns(data.columns)
    selectedKeywordIds.value = getDefaultSelectedColumns(data.columns, analyses)
    keywordsConfirmed.value = false
    if (maxCompletedStep.value < 2) maxCompletedStep.value = 2
  }

  /** 步骤3：确认关键词 */
  function setSelectedKeywords(ids: string[]): void {
    const fp = JSON.stringify(ids)
    if (fp === keywordsFp.value && keywordsConfirmed.value) {
      if (maxCompletedStep.value < 3) maxCompletedStep.value = 3
      return
    }
    keywordsFp.value = fp
    invalidateAfterStep(3)
    selectedKeywordIds.value = ids
    keywordsConfirmed.value = ids.length > 0
    // 构建默认命名段
    if (ids.length > 0) {
      const segs: NamingSegment[] = []
      for (let i = 0; i < ids.length; i++) {
        const col = tableData.value?.columns.find((c) => c.id === ids[i])
        if (col) {
          if (i > 0) segs.push({ id: `c_${Date.now()}_${i}`, type: 'connector', label: '-', value: '-' })
          segs.push({ id: `k_${ids[i]}`, type: 'keyword', label: col.name, value: ids[i]! })
        }
      }
      namingSegments.value = segs
    }
    if (maxCompletedStep.value < 3) maxCompletedStep.value = 3
  }

  /** 步骤4：确认命名规则并生成新文件名（含文件-花名册匹配） */
  function setNamingSegments(segs: NamingSegment[]): void {
    const fp = JSON.stringify(segs.map((s) => ({ t: s.type, v: s.value })))
    // 检查是否需要重建：指纹未变但文件名可能已被前置步骤失效清空
    const needRebuild = fileEntries.value.length > 0
      && fileEntries.value.some(e => e.newName === null && e.status !== 'skipped')
    if (fp === namingFp.value && namingSegments.value.length > 0 && !needRebuild) {
      if (maxCompletedStep.value < 4) maxCompletedStep.value = 4
      return
    }
    namingFp.value = fp
    namingSegments.value = segs

    // 先清除旧的命名结果，再重新构建
    invalidateAfterStep(4)

    if (fileEntries.value.length > 0 && tableData.value) {
      const allCols = tableData.value.columns
      const kwColsSorted = sortByPriority(
        analyzeColumns(allCols.filter((c) => selectedKeywordIds.value.includes(c.id))),
      ).map((a) => allCols.find((c) => c.id === a.columnId)!).filter(Boolean)

      let result = buildAllFileNames(
        fileEntries.value, segs, allCols, kwColsSorted, tableData.value.rows,
      )
      result = detectConflicts(result)
      fileEntries.value = result
    } else if (fileEntries.value.length > 0) {
      fileEntries.value = fileEntries.value.map((e) => ({
        ...e, newName: e.name, status: 'ready' as const,
      }))
      fileEntries.value = detectConflicts(fileEntries.value)
    }
    if (maxCompletedStep.value < 4) maxCompletedStep.value = 4
  }

  /** 获取文件-花名册匹配信息 */
  const fileMatchInfo = computed(() => {
    if (!tableData.value || fileEntries.value.length === 0) return []
    const kwCols = keywordColumns.value
    if (kwCols.length === 0) return []
    const sorted = sortByPriority(analyzeColumns(kwCols))
      .map((a) => kwCols.find((c) => c.id === a.columnId)!)
      .filter(Boolean)
    return matchFilesToRows(fileEntries.value, sorted)
  })

  /** 通过路径A直接使用原名（当路径B也完成时可用） */
  function completeStep1PathA(): void {
    if (fileEntries.value.length === 0) return
    fileEntries.value = fileEntries.value.map((e) => ({
      ...e,
      newName: e.name,
      status: 'ready' as const,
    }))
    fileEntries.value = detectConflicts(fileEntries.value)
    if (maxCompletedStep.value < 5) maxCompletedStep.value = 5
  }

  /* ---- 手动修正 ---- */
  function setManualFileName(index: number, newName: string): void {
    const entry = fileEntries.value[index]
    if (!entry) return
    fileEntries.value[index] = { ...entry, newName, status: 'ready' }
    fileEntries.value = detectConflicts(fileEntries.value)
  }

  function skipFile(index: number): void {
    const entry = fileEntries.value[index]
    if (!entry) return
    fileEntries.value[index] = { ...entry, status: 'skipped' }
  }

  function setOSType(os: OSType): void { osType.value = os }
  function updateColumnName(columnId: string, newName: string): void {
    if (!tableData.value) return
    const col = tableData.value.columns.find((c) => c.id === columnId)
    if (col) { col.name = newName; tableData.value = { ...tableData.value } }
  }
  function addCustomConnector(connector: string): void {
    if (!customConnectors.value.includes(connector)) customConnectors.value.push(connector)
  }

  /* ==================== 失效逻辑 ==================== */

  /** 使 stepId 之后的所有步骤失效 */
  function invalidateAfterStep(stepId: number): void {
    if (stepId >= 5) return
    // 步骤4数据（命名规则）← 步骤1/2/3修改触发
    if (stepId <= 3) { namingSegments.value = []; namingFp.value = '' }
    // 步骤3数据（关键词确认）← 步骤1/2修改触发
    if (stepId <= 2) { selectedKeywordIds.value = []; keywordsConfirmed.value = false; keywordsFp.value = '' }
    // 步骤5数据（新文件名）← 任何前置步骤修改触发
    if (stepId <= 4) {
      fileEntries.value = fileEntries.value.map((e) => ({
        ...e, newName: null, status: 'ready' as const,
      }))
    }
    if (maxCompletedStep.value > stepId) maxCompletedStep.value = stepId
  }

  /* ---- 步骤5解锁后用户需确认方可进入（智能跳转逻辑） ---- */
  const showJumpDialog = ref(false)
  /** 步骤1完成后调用：判断下一步走法 */
  function afterStep1Complete(): 'step2' | 'step5' | 'dialog' {
    if (!step5Unlocked.value) return 'step2'  // 路径B未完成 → 强制引导步骤2
    // 路径B已完成 → 弹出选择
    showJumpDialog.value = true
    return 'dialog'
  }
  function dismissJumpDialog(): void { showJumpDialog.value = false }

  /* ==================== 持久化 ==================== */

  function toPersistedState(): AppPersistedState {
    return {
      version: 1,
      fileEntries: JSON.parse(JSON.stringify(fileEntries.value)),
      osType: osType.value,
      tableData: tableData.value ? JSON.parse(JSON.stringify(tableData.value)) : null,
      selectedKeywordIds: [...selectedKeywordIds.value],
      namingSegments: JSON.parse(JSON.stringify(namingSegments.value)),
      customConnectors: [...customConnectors.value],
      currentStep: currentStep.value,
      maxCompletedStep: maxCompletedStep.value,
    }
  }

  function restoreState(state: AppPersistedState): void {
    fileEntries.value = state.fileEntries
    if (state.fileEntries.length > 0) {
      fileNamesFp.value = JSON.stringify(state.fileEntries.map((e) => e.originalName))
    }
    // 迁移旧版 OSType ('windows' → 'windows-ps')
    osType.value = state.osType === 'windows' as any ? 'windows-ps' : state.osType
    tableData.value = state.tableData
    if (state.tableData) {
      tableDataFp.value = JSON.stringify({
        cols: state.tableData.columns.map((c) => c.name),
        len: state.tableData.rows.length,
      })
    }
    selectedKeywordIds.value = state.selectedKeywordIds
    namingSegments.value = state.namingSegments
    customConnectors.value = state.customConnectors
    currentStep.value = state.currentStep
    maxCompletedStep.value = state.maxCompletedStep
  }

  function resetAll(): void {
    clearState()
    const d = createDefaultState()
    fileEntries.value = d.fileEntries; fileNamesFp.value = ''
    osType.value = d.osType
    tableData.value = d.tableData; tableDataFp.value = ''
    selectedKeywordIds.value = d.selectedKeywordIds; keywordsConfirmed.value = false; keywordsFp.value = ''
    namingSegments.value = d.namingSegments; namingFp.value = ''
    customConnectors.value = d.customConnectors
    currentStep.value = d.currentStep; maxCompletedStep.value = d.maxCompletedStep
    showJumpDialog.value = false
  }

  function initFromStorage(): void {
    const saved = loadState()
    if (saved) restoreState(saved)
  }

  // 自动持久化
  watch(() => toPersistedState(), (s) => saveState(s), { deep: true })
  if (typeof window !== 'undefined') {
    window.addEventListener('beforeunload', () => saveStateSync(toPersistedState()))
  }

  /* ==================== 导出 ==================== */

  return {
    // 状态
    fileEntries, osType, tableData, selectedKeywordIds, keywordsConfirmed,
    namingSegments, customConnectors, currentStep, maxCompletedStep,
    showJumpDialog,
    // 计算属性
    steps, routeASteps, routeBSteps,
    hasFileNames, hasTableData, hasKeywords, hasNamingRules,
    pathAComplete, pathBComplete, step5Unlocked,
    statusHint, keywordColumns, columnAnalyses, stats, maxAccessibleStep, fileMatchInfo,
    // 方法
    getStepStatus, canAccessStep, navigateToStep,
    setFileNames, setTableData, setSelectedKeywords, setNamingSegments,
    completeStep1PathA,
    setManualFileName, skipFile, setOSType, updateColumnName, addCustomConnector,
    invalidateAfterStep,
    afterStep1Complete, dismissJumpDialog,
    initFromStorage, resetAll, toPersistedState, restoreState,
  }
})
