/**
 * 网页端引擎的契约测试。
 *
 * 覆盖：
 * - 不支持的能力一律抛 `EngineError('UNSUPPORTED')`；
 * - 能力位全为 false；
 * - 花名册三条输入路径（文件 / 文本 / 矩阵）；
 * - 工作流规则（空状态 → `NO_ROSTER`）；
 * - 重命名计划（映射 → pairs / problems / 冲突编号）；
 * - 持久化往返与脏数据清理。
 *
 * 只跑这一个文件：`pnpm exec vitest run src/engine/__tests__/engine.web.test.ts`
 */

import { beforeEach, describe, expect, it } from 'vitest'
import { utils, write } from 'xlsx'
import { STATE_SCHEMA_VERSION, type RosterData } from '@formatname/core-ts/types'

import { EngineError, type WorkflowState } from '../contract'
import { WEB_STATE_KEY, createWebEngine } from '../web'

const engine = createWebEngine()

/** 一份两列两行的花名册。 */
const roster: RosterData = {
  headers: ['姓名', '学号'],
  rows: [
    ['张三', '01'],
    ['李四', '02'],
  ],
  source: 'csv',
}

/** 只用「姓名」列的格式。 */
const segments = [{ id: 'field-name', kind: 'field' as const, value: '姓名' }]

/** 空工作流状态。 */
function emptyState(): WorkflowState {
  return {
    step: 1,
    rosterFingerprint: '',
    roster: null,
    selectedKeywords: [],
    formatSegments: [],
    fileSource: { mode: 'pasted-list', entries: [] },
    mappings: [],
    version: STATE_SCHEMA_VERSION,
    revision: 0,
    updatedAt: '',
  }
}

/** 捕获异常：没抛就当测试失败。 */
async function captureError(run: () => Promise<unknown>): Promise<EngineError> {
  try {
    await run()
  } catch (error) {
    if (error instanceof EngineError) return error
    throw error
  }
  throw new Error('预期抛出 EngineError，但没有')
}

describe('网页端引擎：能力位', () => {
  it('kind 是 web', () => {
    expect(engine.kind).toBe('web')
  })

  it('能力位全部为 false', () => {
    expect(engine.capabilities).toEqual({
      listFolder: false,
      executeRename: false,
      undoRename: false,
      pickFolder: false,
      cliGuide: false,
      sharedState: false,
      plugins: false,
    })
    for (const value of Object.values(engine.capabilities)) {
      expect(value).toBe(false)
    }
  })
})

describe('网页端引擎：不支持的能力', () => {
  it('listFolder 抛 UNSUPPORTED', async () => {
    const error = await captureError(() => engine.listFolder('C:\\作业'))
    expect(error).toBeInstanceOf(EngineError)
    expect(error.code).toBe('UNSUPPORTED')
  })

  it('renameFiles 抛 UNSUPPORTED', async () => {
    const error = await captureError(() =>
      engine.renameFiles('C:\\作业', { pairs: [], problems: [], duplicateCount: 0, targets: [] }),
    )
    expect(error).toBeInstanceOf(EngineError)
    expect(error.code).toBe('UNSUPPORTED')
  })

  it('undoRename 抛 UNSUPPORTED', async () => {
    const error = await captureError(() => engine.undoRename('C:\\作业'))
    expect(error).toBeInstanceOf(EngineError)
    expect(error.code).toBe('UNSUPPORTED')
  })

  it('pickFolder 抛 UNSUPPORTED', async () => {
    const error = await captureError(() => engine.pickFolder())
    expect(error).toBeInstanceOf(EngineError)
    expect(error.code).toBe('UNSUPPORTED')
  })

  it('cliStatus 不抛错，返回「未检测到」', async () => {
    const status = await engine.cliStatus()
    expect(status.found).toBe(false)
    expect(status.expectedVersion).toMatch(/^\d+\.\d+\.\d+/)
    expect(status.downloadUrl).toMatch(/^https:\/\//)
    expect(status.releaseUrl).toMatch(/^https:\/\//)
    expect(Array.isArray(status.installHint)).toBe(true)
  })

  it('订阅状态变化是空实现：网页端的状态就在 localStorage 里', async () => {
    const dispose = await engine.onStateChanged(() => {})
    expect(typeof dispose).toBe('function')
    dispose()
  })
})

describe('网页端引擎：花名册解析', () => {
  it('parseRosterText 解析 CSV，返回正确的表头与数据行', async () => {
    const parsed = await engine.parseRosterText({
      text: '姓名,学号\n张三,01\n李四,02\n',
      delimiter: null,
      hasHeader: true,
    })
    expect(parsed?.headers).toEqual(['姓名', '学号'])
    expect(parsed?.rows).toEqual([
      ['张三', '01'],
      ['李四', '02'],
    ])
    expect(parsed?.source).toBe('clipboard-text')
  })

  it('parseRosterText 自动探测分隔符', async () => {
    const parsed = await engine.parseRosterText({
      text: '姓名\t学号\n张三\t01',
      hasHeader: true,
    })
    expect(parsed?.headers).toEqual(['姓名', '学号'])
    expect(parsed?.rows).toEqual([['张三', '01']])
  })

  it('parseRosterText 给出文件名时按扩展名决定来源', async () => {
    const parsed = await engine.parseRosterText({
      text: '姓名,学号\n张三,01',
      hasHeader: true,
      fileName: '名单.csv',
    })
    expect(parsed?.source).toBe('csv')
  })

  it('parseRosterTable 直接把矩阵变成花名册', async () => {
    const parsed = await engine.parseRosterTable({
      matrix: [
        ['姓名', '学号'],
        ['张三', '01'],
      ],
      hasHeader: true,
      source: 'clipboard-html',
    })
    expect(parsed?.headers).toEqual(['姓名', '学号'])
    expect(parsed?.rows).toEqual([['张三', '01']])
    expect(parsed?.source).toBe('clipboard-html')
  })

  it('parseRosterFile 解析 CSV 文件', async () => {
    const bytes = new TextEncoder().encode('姓名,学号\n张三,01\n李四,02')
    const parsed = await engine.parseRosterFile({ name: '名单.csv', mime: 'text/csv', bytes })
    expect(parsed?.headers).toEqual(['姓名', '学号'])
    expect(parsed?.rows).toEqual([
      ['张三', '01'],
      ['李四', '02'],
    ])
    expect(parsed?.source).toBe('csv')
  })

  it('parseRosterFile 解析工作簿', async () => {
    const sheet = utils.aoa_to_sheet([
      ['姓名', '学号'],
      ['张三', '01'],
      ['李四', '02'],
    ])
    const book = utils.book_new()
    utils.book_append_sheet(book, sheet, '名单')
    const bytes = new Uint8Array(write(book, { type: 'array', bookType: 'xlsx' }))
    const parsed = await engine.parseRosterFile({ name: '名单.xlsx', mime: '', bytes })
    expect(parsed?.headers).toEqual(['姓名', '学号'])
    expect(parsed?.rows).toEqual([
      ['张三', '01'],
      ['李四', '02'],
    ])
    expect(parsed?.source).toBe('xlsx')
  })

  it('parseRosterFile 遇到 .txt 抛 INVALID_INPUT', async () => {
    const bytes = new TextEncoder().encode('姓名,学号')
    const error = await captureError(() =>
      engine.parseRosterFile({ name: '名单.txt', mime: 'text/plain', bytes }),
    )
    expect(error.code).toBe('INVALID_INPUT')
  })

  it('rosterFingerprint 对同一份内容给出同一个指纹', async () => {
    const first = await engine.rosterFingerprint(roster)
    const second = await engine.rosterFingerprint({ ...roster, source: 'clipboard-text' })
    expect(first).toBe(second)
  })
})

describe('网页端引擎：工作流规则', () => {
  it('空状态求值得到 NO_ROSTER', async () => {
    const evaluation = await engine.evaluate(emptyState())
    expect(evaluation.blockReason).toBe('NO_ROSTER')
    expect(evaluation.canAdvance).toBe(false)
    expect(evaluation.clampedStep).toBe(1)
  })

  it('有花名册但没关键词时阻塞在 NO_KEYWORD', async () => {
    // 阻塞原因看的是**当前步骤**的条件：第 2 步才轮到「有没有关键词」。
    const state = { ...emptyState(), step: 2 as const, roster, rosterFingerprint: 'x:2' }
    const evaluation = await engine.evaluate(state)
    expect(evaluation.blockReason).toBe('NO_KEYWORD')
    expect(evaluation.canAdvance).toBe(false)
    // furthestReachable 不会低于当前步骤（数据缺口由 clampedStep 表达）。
    expect(evaluation.furthestReachable).toBe(2)
    expect(evaluation.clampedStep).toBe(2)
  })

  it('sanitizeState 丢弃非法状态', async () => {
    expect(await engine.sanitizeState(null)).toBeNull()
    expect(await engine.sanitizeState({ ...emptyState(), version: 99 })).toBeNull()
    const clean = await engine.sanitizeState({ ...emptyState(), step: 3 })
    expect(clean?.step).toBe(3)
  })
})

describe('网页端引擎：重命名计划', () => {
  it('按映射生成 pairs，未映射的文件进 problems', async () => {
    const plan = await engine.buildRenamePlan({
      entries: ['old-1.docx', 'old-2.docx'],
      mappings: [{ fileName: 'old-1.docx', rowIndex: 0 }],
      roster,
      segments,
    })
    expect(plan.pairs).toEqual([{ from: 'old-1.docx', to: '张三.docx' }])
    expect(plan.problems).toEqual([{ code: 'UNMAPPED', fileName: 'old-2.docx' }])
    expect(plan.duplicateCount).toBe(0)
  })

  it('重名时按 suffix 策略编号', async () => {
    const plan = await engine.buildRenamePlan({
      entries: ['a.docx', 'b.docx'],
      mappings: [
        { fileName: 'a.docx', rowIndex: 0 },
        { fileName: 'b.docx', rowIndex: 0 },
      ],
      roster,
      segments,
      onConflict: 'suffix',
    })
    expect(plan.pairs).toEqual([
      { from: 'a.docx', to: '张三.docx' },
      { from: 'b.docx', to: '张三(1).docx' },
    ])
    expect(plan.duplicateCount).toBe(1)
  })

  it('重名时按 skip 策略整批跳过', async () => {
    const plan = await engine.buildRenamePlan({
      entries: ['a.docx', 'b.docx'],
      mappings: [
        { fileName: 'a.docx', rowIndex: 0 },
        { fileName: 'b.docx', rowIndex: 0 },
      ],
      roster,
      segments,
      onConflict: 'skip',
    })
    expect(plan.pairs).toEqual([])
    expect(plan.problems.map((item) => item.code)).toEqual(['CONFLICT_SKIPPED', 'CONFLICT_SKIPPED'])
  })

  it('生成 PowerShell 重命名命令', async () => {
    const command = await engine.generateRenameCommands(
      [{ from: 'old-1.docx', to: '张三.docx' }],
      'powershell',
    )
    expect(command).toBe("Rename-Item -LiteralPath 'old-1.docx' -NewName '张三.docx'")
  })

  it('生成列文件名命令', async () => {
    expect(await engine.generateListCommands('powershell')).toBe('Get-ChildItem -File -Name')
    expect(await engine.generateListCommands('linux-bash', true)).toContain('xclip')
  })
})

describe('网页端引擎：持久化', () => {
  beforeEach(() => {
    localStorage.clear()
  })

  it('save → load 往返一致', async () => {
    const state: WorkflowState = {
      ...emptyState(),
      step: 3,
      roster,
      rosterFingerprint: 'abc:2',
      selectedKeywords: ['姓名'],
      formatSegments: segments,
      fileSource: { mode: 'pasted-list', pastedText: 'old-1.docx', entries: ['old-1.docx'] },
      mappings: [{ fileName: 'old-1.docx', rowIndex: 0 }],
    }

    const saved = await engine.saveState(state)
    expect(saved.revision).toBe(1)

    const loaded = await engine.loadState()
    expect(loaded).not.toBeNull()
    expect(loaded?.step).toBe(3)
    expect(loaded?.roster?.headers).toEqual(['姓名', '学号'])
    expect(loaded?.roster?.rows).toEqual([
      ['张三', '01'],
      ['李四', '02'],
    ])
    expect(loaded?.selectedKeywords).toEqual(['姓名'])
    expect(loaded?.formatSegments).toEqual(segments)
    expect(loaded?.fileSource.entries).toEqual(['old-1.docx'])
    expect(loaded?.mappings).toEqual([{ fileName: 'old-1.docx', rowIndex: 0 }])
    expect(loaded?.revision).toBe(1)
    expect(loaded?.updatedAt).toMatch(/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}/)
  })

  it('每次保存都递增 revision', async () => {
    const first = await engine.saveState(emptyState())
    const second = await engine.saveState(emptyState())
    expect(first.revision).toBe(1)
    expect(second.revision).toBe(2)
    expect((await engine.loadState())?.revision).toBe(2)
  })

  it('写入非法 JSON 后 loadState 返回 null 并清掉键', async () => {
    localStorage.setItem(WEB_STATE_KEY, '{ 这不是合法 JSON')
    const loaded = await engine.loadState()
    expect(loaded).toBeNull()
    expect(localStorage.getItem(WEB_STATE_KEY)).toBeNull()
  })

  it('clearState 删掉状态键', async () => {
    await engine.saveState(emptyState())
    expect(localStorage.getItem(WEB_STATE_KEY)).not.toBeNull()
    await engine.clearState()
    expect(localStorage.getItem(WEB_STATE_KEY)).toBeNull()
    expect(await engine.loadState()).toBeNull()
  })

  it('没有存过状态时 loadState 返回 null', async () => {
    expect(await engine.loadState()).toBeNull()
  })
})

describe('网页端引擎：其它能力', () => {
  it('os() 依据 User-Agent 推断系统', async () => {
    // 测试环境固定为 Windows UA（src/test/setup.ts）。
    expect(await engine.os()).toBe('windows')
  })

  it('parseFileList 清洗粘贴的文件名列表', async () => {
    expect(await engine.parseFileList('a.docx\r\nb.docx\n\n')).toEqual(['a.docx', 'b.docx'])
  })

  it('matchFiles 按关键词匹配文件名', async () => {
    const results = await engine.matchFiles({
      entries: ['张三-01.docx', '李四-02.docx'],
      roster,
      keywords: ['姓名'],
      segments,
    })
    expect(results.map((item) => item.rowIndex)).toEqual([0, 1])
    expect(results.every((item) => item.status === 'matched')).toBe(true)
  })

  it('columnStats 与 recommendKeywords 走核心规则', async () => {
    const stats = await engine.columnStats(roster)
    expect(stats).toHaveLength(2)
    expect(stats[0].header).toBe('姓名')
    const recommendation = await engine.recommendKeywords(stats)
    expect(recommendation.headers).toContain('姓名')
  })
})
