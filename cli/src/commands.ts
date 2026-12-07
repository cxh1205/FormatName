/**
 * 命令处理。每个命令先算出结构化结果，再统一以 JSON 或人类可读文本输出。
 *
 * 领域逻辑（匹配、命名、推荐、计划、推进规则）全部复用 src/lib 的纯函数；
 * 这里只做「把命令行参数翻译成对状态的修改」与「把状态翻译成可读输出」。
 */

import fs from 'node:fs'
import path from 'node:path'
import { computeColumnStats } from '../../src/lib/keywords'
import { recommendKeywords } from '../../src/lib/keywordStrategy'
import { matchFiles } from '../../src/lib/matching'
import { buildRenamePlan } from '../../src/lib/renamePlan'
import { parseFileList } from '../../src/lib/fileList'
import { defaultFormatSegments } from '../../src/lib/naming'
import { defaultShellFor, generateRenameCommands, isShellKind, type ShellKind } from '../../src/lib/shell'
import {
  advanceBlockReason,
  resetAfterFileSourceChange,
  resetAfterFormatChange,
  resetAfterKeywordChange,
  resetAfterRosterChange,
  rosterFingerprint,
} from '../../src/lib/workflowRules'
import { STEPS, type FileSourceState, type MappingPair, type WorkflowState } from '../../src/lib/types'
import { boolFlag, firstFlag, listFlag, strFlag } from './args'
import type { ParsedArgs } from './types'
import type { FmnContext } from './context'
import { persistContext } from './context'
import { formatLabel, parseFormatTemplate, presetById, FORMAT_PRESETS } from './format'
import { helpText } from './help'
import {
  fail,
  listDirectory,
  printResult,
  readTextFile,
  renameFilesInFolder,
  writeManifest,
} from './io'
import { cliOS } from './platform'
import { importRosterFile } from './roster'
import { installSkill, SKILL_MD } from './skill'
import { effectiveStep } from './state'

function setState(ctx: FmnContext, next: WorkflowState): void {
  ctx.config.state = next
  persistContext(ctx)
}

function currentShell(ctx: FmnContext, args: ParsedArgs): ShellKind {
  const requested = strFlag(args, 'shell')
  if (requested && isShellKind(requested)) return requested
  if (requested) fail(ctx.opts, `不支持的 shell：${requested}`)
  return ctx.config.shell ?? defaultShellFor(cliOS())
}

/** 根据当前步骤给出下一步建议命令。 */
function nextCommand(step: number): string {
  switch (step) {
    case 1:
      return 'fmn roster <文件.xlsx|csv>'
    case 2:
      return 'fmn keywords --set <列名>[,<列名>...]'
    case 3:
      return 'fmn format --custom "{字段}_{字段}"'
    case 4:
      return 'fmn files --folder <作业目录>'
    case 5:
      return 'fmn map --auto'
    default:
      return 'fmn run --dry-run'
  }
}

function rosterSummary(state: WorkflowState) {
  const roster = state.roster
  if (!roster) return null
  return {
    headers: roster.headers,
    rows: roster.rows.length,
    source: roster.source,
    preview: roster.rows.slice(0, 3),
  }
}

/** 核心只返回码，CLI 侧按码表映射成中文文案。 */
const REASON_TEXT: Record<string, string> = {
  RECOMMENDED: '已推荐 {count} 列：号码类优先，姓名类次之，其余唯一列一并勾选',
  FALLBACK_UNIQUE: '没有无重复列，先选唯一值最多的一列',
  NONE: '没有适合作为关键词的列（短序号或长文本不建议参与匹配）',
}

const BLOCK_TEXT: Record<string, string> = {
  NO_ROSTER: '请先解析花名册',
  NO_KEYWORD: '至少勾选一个关键词列',
  NO_FORMAT_FIELD: '命名格式中至少需要一个字段',
  NO_FILES: '请先准备文件清单',
  UNMAPPED_FILES: '还有文件未映射到学生',
}

const PROBLEM_TEXT: Record<string, string> = {
  UNMAPPED: '还没有映射到学生',
  EMPTY_TARGET: '生成不出新文件名，请检查格式或映射',
  CONFLICT_SKIPPED: '目标名与其它文件冲突，已跳过',
  CONFLICT_BLOCKED: '目标名与其它文件冲突，操作已中止',
}

const FAILURE_TEXT: Record<string, string> = {
  SOURCE_NOT_FOUND: '源文件不存在',
  TARGET_EXISTS: '目标已存在',
  PERMISSION_DENIED: '没有权限',
  INVALID_NAME: '文件名不合法',
  IO_ERROR: '读写失败',
}

function reasonText(code: string, count: number): string {
  return (REASON_TEXT[code] ?? code).replace(/\{count\}/g, String(count))
}

function keywordSuggestion(state: WorkflowState) {
  if (!state.roster) return null
  const recommendation = recommendKeywords(computeColumnStats(state.roster))
  return {
    selected: state.selectedKeywords,
    recommended: recommendation.headers,
    skipped: recommendation.skipped.map((item) => item.header),
    reasonCode: recommendation.reasonCode,
    reason: reasonText(recommendation.reasonCode, recommendation.headers.length),
  }
}

/** fmn status：进度、摘要、下一步。 */
function cmdStatus(ctx: FmnContext, _args: ParsedArgs): void {
  const state = ctx.config.state
  const step = effectiveStep(state)
  const meta = STEPS[step - 1]
  const blockCode = advanceBlockReason(state, step)
  const blockReason = blockCode === null ? null : (BLOCK_TEXT[blockCode] ?? blockCode)
  const entries = state.fileSource.entries

  const data = {
    configPath: ctx.configPath,
    step,
    stepTitle: meta.title,
    stepHint: meta.hint,
    blockReason,
    canAdvance: blockReason === null,
    nextCommand: nextCommand(step),
    roster: rosterSummary(state),
    keywords: keywordSuggestion(state),
    format: formatLabel(state.formatSegments),
    files: { count: entries.length, sample: entries.slice(0, 10) },
    mappings: {
      total: entries.length,
      mapped: state.mappings.length,
      pending: entries.length - state.mappings.length,
    },
  }

  printResult(ctx.opts, { ok: true, data }, (d) => {
    const lines = [
      `步骤 ${d.step}/6 · ${d.stepTitle}`,
      d.canAdvance ? '本步已就绪，可以继续。' : `阻塞：${d.blockReason}`,
      `下一步：${d.nextCommand}`,
      `配置：${d.configPath}`,
    ]
    if (d.roster) lines.push(`花名册：${d.roster.rows} 行 × ${d.roster.headers.length} 列`)
    if (d.keywords) lines.push(`关键词：${d.keywords.selected.join(', ') || '（未选择）'}`)
    lines.push(`格式：${d.format}`)
    lines.push(`文件：${d.files.count} 个`)
    lines.push(`映射：${d.mappings.mapped} / ${d.mappings.total}`)
    return lines.join('\n')
  })
}

/** fmn roster：导入或查看花名册。 */
async function cmdRoster(ctx: FmnContext, args: ParsedArgs): Promise<void> {
  const file = args.positionals[0]
  const state = ctx.config.state

  if (!file) {
    const data = rosterSummary(state)
    if (!data) {
      printResult(ctx.opts, { ok: true, data: null }, () => '还没有花名册，用 fmn roster <文件> 导入。')
      return
    }
    printResult(ctx.opts, { ok: true, data }, (d) => `花名册：${d.rows} 行 × ${d.headers.length} 列\n表头：${d.headers.join('、')}`)
    return
  }

  try {
    const roster = await importRosterFile(file, !boolFlag(args, 'no-header'))
    const next = resetAfterRosterChange(state, roster)
    if (next) setState(ctx, next)
    else setState(ctx, { ...state, roster, rosterFingerprint: rosterFingerprint(roster) })
    const data = {
      headers: roster.headers,
      rows: roster.rows.length,
      source: roster.source,
      step: effectiveStep(ctx.config.state),
    }
    printResult(ctx.opts, { ok: true, data }, (d) => `已导入花名册：${d.rows} 行 × ${d.headers.length} 列（当前步骤 ${d.step}/6）`)
  } catch (error) {
    fail(ctx.opts, error instanceof Error ? error.message : String(error))
  }
}

/** fmn keywords：统计、建议、设置。 */
function cmdKeywords(ctx: FmnContext, args: ParsedArgs): void {
  const state = ctx.config.state
  const roster = state.roster

  if (!roster) {
    fail(ctx.opts, '还没有花名册，请先 fmn roster <文件>')
    return
  }

  const stats = computeColumnStats(roster)
  const recommendation = recommendKeywords(stats)

  if (boolFlag(args, 'list') || boolFlag(args, 'suggest')) {
    const data = {
      columns: stats.map((item) => ({
        header: item.header,
        nonEmpty: item.nonEmpty,
        unique: item.unique,
        duplicateGroups: item.duplicateGroups,
        nonEmptyRate: item.nonEmptyRate,
        allNumeric: item.allNumeric,
        maxDigits: item.maxDigits,
        maxLength: item.maxLength,
      })),
      recommended: recommendation.headers,
      skipped: recommendation.skipped.map((item) => item.header),
      reasonCode: recommendation.reasonCode,
      reason: reasonText(recommendation.reasonCode, recommendation.headers.length),
    }
    printResult(ctx.opts, { ok: true, data }, (d) => {
      if (boolFlag(args, 'suggest')) return d.recommended.join(',')
      const lines = [`推荐：${d.recommended.join(', ') || '（无）'}`, `原因：${d.reason}`]
      if (d.skipped.length > 0) lines.push(`跳过：${d.skipped.join('、')}`)
      lines.push('列统计：')
      for (const column of d.columns) {
        lines.push(`  ${column.header} · 非空 ${column.nonEmpty} · 唯一 ${column.unique} · 重复组 ${column.duplicateGroups}`)
      }
      return lines.join('\n')
    })
    return
  }

  const setValue = firstFlag(args, 'set')
  if (setValue !== undefined) {
    const keywords = setValue
      .split(/[,，]/)
      .map((item) => item.trim())
      .filter((item) => item !== '')
    const unknown = keywords.filter((keyword) => !roster.headers.includes(keyword))
    if (unknown.length > 0) {
      fail(ctx.opts, `关键词不在表头中：${unknown.join('、')}（可用：${roster.headers.join('、')}）`)
      return
    }
    setState(ctx, resetAfterKeywordChange(state, keywords))
    printResult(ctx.opts, { ok: true, data: { keywords } }, (d) => `已设置关键词：${d.keywords.join(', ')}`)
    return
  }

  const data = keywordSuggestion(state)
  printResult(ctx.opts, { ok: true, data }, (d) => {
    const lines = [`当前关键词：${d?.selected.join(', ') || '（未选择）'}`]
    if (d) {
      lines.push(`推荐：${d.recommended.join(', ') || '（无）'}`)
      if (d.skipped.length > 0) lines.push(`跳过：${d.skipped.join('、')}`)
      lines.push(`原因：${d.reason}`)
    }
    return lines.join('\n')
  })
}

/** fmn format：预设 / 自定义模板 / 查看。 */
function cmdFormat(ctx: FmnContext, args: ParsedArgs): void {
  const state = ctx.config.state
  const roster = state.roster

  if (!roster) {
    fail(ctx.opts, '还没有花名册，请先 fmn roster <文件>')
    return
  }

  if (boolFlag(args, 'list')) {
    const data = {
      presets: FORMAT_PRESETS.map((preset) => ({ id: preset.id, name: preset.name, description: preset.description })),
      fields: roster.headers,
      current: formatLabel(state.formatSegments),
    }
    printResult(ctx.opts, { ok: true, data }, (d) => {
      const lines = [`当前格式：${d.current}`, '预设：']
      for (const preset of d.presets) lines.push(`  ${preset.id}  ${preset.name} —— ${preset.description}`)
      lines.push(`可用字段：${d.fields.join('、')}`)
      return lines.join('\n')
    })
    return
  }

  const presetId = strFlag(args, 'preset')
  const template = strFlag(args, 'custom') ?? strFlag(args, 'template') ?? firstFlag(args, 'custom')

  if (presetId !== undefined) {
    const preset = presetById(presetId)
    if (!preset) fail(ctx.opts, `未知预设：${presetId}（可用：${FORMAT_PRESETS.map((item) => item.id).join('、')}）`)
    const segments = preset.build(state.selectedKeywords, roster)
    if (!segments) fail(ctx.opts, `预设「${presetId}」在当前关键词里找不到可用的字段`)
    setState(ctx, resetAfterFormatChange(state, segments))
    printResult(ctx.opts, { ok: true, data: { format: formatLabel(segments) } }, (d) => `已设置格式：${d.format}`)
    return
  }

  if (template !== undefined) {
    try {
      const segments = parseFormatTemplate(template, roster.headers)
      setState(ctx, resetAfterFormatChange(state, segments))
      printResult(ctx.opts, { ok: true, data: { format: formatLabel(segments) } }, (d) => `已设置格式：${d.format}`)
    } catch (error) {
      fail(ctx.opts, error instanceof Error ? error.message : String(error))
    }
    return
  }

  const data = { format: formatLabel(state.formatSegments), fields: roster.headers }
  printResult(ctx.opts, { ok: true, data }, (d) => `当前格式：${d.format}\n可用字段：${d.fields.join('、')}`)
}

/** fmn files：目录 / 粘贴文件 / 查看。 */
function cmdFiles(ctx: FmnContext, args: ParsedArgs): void {
  const state = ctx.config.state
  const folder = strFlag(args, 'folder') ?? ctx.opts.folder
  const pasteFile = strFlag(args, 'paste-file')

  if (folder !== undefined) {
    try {
      const result = listDirectory(folder)
      const fileSource: FileSourceState = {
        mode: 'folder',
        folderPath: result.folder,
        entries: result.files.map((file) => file.name),
      }
      setState(ctx, resetAfterFileSourceChange(state, fileSource))
      ctx.config.folder = result.folder
      persistContext(ctx)
      printResult(ctx.opts, { ok: true, data: { count: fileSource.entries.length, folder: result.folder } }, (d) => `已列出 ${d.count} 个文件：${d.folder}`)
    } catch (error) {
      fail(ctx.opts, error instanceof Error ? error.message : String(error))
    }
    return
  }

  if (pasteFile !== undefined) {
    try {
      const text = readTextFile(pasteFile)
      const entries = parseFileList(text)
      const fileSource: FileSourceState = { mode: 'pasted-list', pastedText: text, entries }
      setState(ctx, resetAfterFileSourceChange(state, fileSource))
      printResult(ctx.opts, { ok: true, data: { count: entries.length } }, (d) => `已解析 ${d.count} 个文件名`)
    } catch (error) {
      fail(ctx.opts, error instanceof Error ? error.message : String(error))
    }
    return
  }

  const entries = state.fileSource.entries
  printResult(ctx.opts, { ok: true, data: { count: entries.length, entries } }, (d) => {
    if (d.count === 0) return '还没有文件清单，用 fmn files --folder <目录> 或 --paste-file <文件>。'
    return d.entries.map((name, index) => `${index + 1}. ${name}`).join('\n')
  })
}

/** fmn map：自动 / 手动 / 自定义 / 清空。 */
function cmdMap(ctx: FmnContext, args: ParsedArgs): void {
  const state = ctx.config.state
  const entries = state.fileSource.entries
  const roster = state.roster

  if (entries.length === 0) fail(ctx.opts, '还没有文件清单，请先 fmn files --folder <目录>')

  if (boolFlag(args, 'auto')) {
    const suggestions = matchFiles(entries, roster, state.selectedKeywords, state.formatSegments)
    const next: MappingPair[] = []
    const skipped: string[] = []
    for (const suggestion of suggestions) {
      if (suggestion.status === 'matched' && suggestion.rowIndex >= 0) {
        next.push({ fileName: suggestion.fileName, rowIndex: suggestion.rowIndex })
      } else {
        skipped.push(suggestion.fileName)
      }
    }
    setState(ctx, { ...state, mappings: next })
    const data = { mapped: next.length, pending: skipped.length, pendingFiles: skipped }
    printResult(ctx.opts, { ok: true, data }, (d) => {
      const lines = [`自动匹配 ${d.mapped} 个，待处理 ${d.pending} 个`]
      for (const name of d.pendingFiles.slice(0, 20)) lines.push(`  ? ${name}`)
      return lines.join('\n')
    })
    return
  }

  if (boolFlag(args, 'clear')) {
    setState(ctx, { ...state, mappings: [] })
    printResult(ctx.opts, { ok: true, data: {} }, () => '已清空映射')
    return
  }

  const setValues = listFlag(args, 'set')
  const customValues = listFlag(args, 'custom')
  if (setValues.length > 0 || customValues.length > 0) {
    const mappings = new Map(state.mappings.map((mapping) => [mapping.fileName, mapping]))
    for (const item of setValues) {
      const eq = item.indexOf('=')
      if (eq < 0) fail(ctx.opts, `--set 需要「文件=行号」格式：${item}`)
      const fileName = item.slice(0, eq).trim()
      const rowIndex = Number.parseInt(item.slice(eq + 1).trim(), 10)
      if (!entries.includes(fileName)) fail(ctx.opts, `文件不在清单里：${fileName}`)
      if (!Number.isInteger(rowIndex) || rowIndex < 0) fail(ctx.opts, `行号必须是 0 起的整数：${item}`)
      mappings.set(fileName, { fileName, rowIndex })
    }
    for (const item of customValues) {
      const eq = item.indexOf('=')
      if (eq < 0) fail(ctx.opts, `--custom 需要「文件=新名」格式：${item}`)
      const fileName = item.slice(0, eq).trim()
      const customName = item.slice(eq + 1).trim()
      if (!entries.includes(fileName)) fail(ctx.opts, `文件不在清单里：${fileName}`)
      if (customName === '') fail(ctx.opts, `新名字不能为空：${item}`)
      mappings.set(fileName, { fileName, rowIndex: -1, customName })
    }
    setState(ctx, { ...state, mappings: [...mappings.values()] })
  }

  const mapped = new Set(state.mappings.map((mapping) => mapping.fileName))
  const data = { mapped: mapped.size, pending: entries.filter((name) => !mapped.has(name)) }
  printResult(ctx.opts, { ok: true, data }, (d) => {
    const lines = [`已映射 ${d.mapped} / ${entries.length}`]
    for (const name of d.pending) lines.push(`  ? ${name}`)
    return lines.join('\n')
  })
}

/** fmn run / plan：dry-run 生成方案，--yes 执行。 */
function cmdRun(ctx: FmnContext, args: ParsedArgs): void {
  const state = ctx.config.state
  const shell = currentShell(ctx, args)
  const plan = buildRenamePlan(state.fileSource.entries, state.mappings, state.roster, state.formatSegments)
  const commands = generateRenameCommands({ pairs: plan.pairs }, shell)

  const doExecute = boolFlag(args, 'yes')
  const data = {
    shell,
    pairs: plan.pairs,
    problems: plan.problems,
    duplicateCount: plan.duplicateCount,
    commands,
    dryRun: !doExecute,
  }

  if (!doExecute) {
    printResult(ctx.opts, { ok: true, data }, (d) => {
      const lines: string[] = []
      if (d.pairs.length === 0) lines.push('没有需要改名的文件。')
      for (const pair of d.pairs) lines.push(`${pair.from}  →  ${pair.to}`)
      if (d.duplicateCount > 0) lines.push(`（${d.duplicateCount} 个文件因重名自动编号）`)
      for (const problem of d.problems) lines.push(`⚠ ${problem.fileName}：${PROBLEM_TEXT[problem.code] ?? problem.code}`)
      if (d.commands !== '') lines.push('\n--- 命令（可粘贴到终端执行） ---\n' + d.commands)
      return lines.join('\n')
    })
    return
  }

  // 执行：需要真实目录。
  if (state.fileSource.mode !== 'folder' || !state.fileSource.folderPath) {
    fail(ctx.opts, '执行重命名需要先用 fmn files --folder <目录> 选择作业文件夹')
    return
  }
  if (plan.pairs.length === 0) {
    printResult(ctx.opts, { ok: true, data: { renamed: 0 } }, () => '没有需要改名的文件。')
    return
  }

  const report = renameFilesInFolder(state.fileSource.folderPath, plan.pairs)
  const manifestPath = writeManifest(state.fileSource.folderPath, plan.pairs, report)
  const result = { renamed: report.renamed, failures: report.failures, manifestPath }
  printResult(ctx.opts, { ok: true, data: result }, (d) => {
    const lines = [`成功重命名 ${d.renamed} 个`]
    for (const failure of d.failures) lines.push(`⚠ ${failure.from}：${FAILURE_TEXT[failure.code] ?? failure.code}`)
    lines.push(`manifest：${d.manifestPath}`)
    return lines.join('\n')
  })
}

/** fmn e2e：从花名册 + 目录一键跑完六步，默认 dry-run，--yes 执行。 */
async function cmdE2e(ctx: FmnContext, args: ParsedArgs): Promise<void> {
  const rosterFile = args.positionals[0] ?? strFlag(args, 'roster')
  const folder = strFlag(args, 'folder') ?? ctx.opts.folder
  const formatTemplate = strFlag(args, 'format') ?? strFlag(args, 'custom')

  if (!rosterFile) fail(ctx.opts, 'e2e 需要 --roster <文件.xlsx|csv> 指定花名册')
  if (!folder) fail(ctx.opts, 'e2e 需要 --folder <作业目录> 指定文件所在目录')

  let state = ctx.config.state
  try {
    // 1 花名册
    const roster = await importRosterFile(rosterFile, !boolFlag(args, 'no-header'))
    state = resetAfterRosterChange(state, roster) ?? { ...state, roster, rosterFingerprint: rosterFingerprint(roster) }
    // 2 关键词：用内置推荐
    const recommendation = recommendKeywords(computeColumnStats(roster))
    state = resetAfterKeywordChange(state, recommendation.headers)
    // 3 格式：自定义模板或默认（关键词下划线连接）
    const segments = formatTemplate
      ? parseFormatTemplate(formatTemplate, roster.headers)
      : defaultFormatSegments(recommendation.headers)
    state = resetAfterFormatChange(state, segments)
    // 4 文件
    const listed = listDirectory(folder)
    state = resetAfterFileSourceChange(state, {
      mode: 'folder',
      folderPath: listed.folder,
      entries: listed.files.map((file) => file.name),
    })
    // 5 映射：采纳可信自动匹配
    const suggestions = matchFiles(state.fileSource.entries, roster, state.selectedKeywords, state.formatSegments)
    state = {
      ...state,
      mappings: suggestions
        .filter((suggestion) => suggestion.status === 'matched' && suggestion.rowIndex >= 0)
        .map((suggestion) => ({ fileName: suggestion.fileName, rowIndex: suggestion.rowIndex })),
    }
    setState(ctx, state)
  } catch (error) {
    fail(ctx.opts, error instanceof Error ? error.message : String(error))
  }

  // 6 执行：复用 cmdRun（默认 dry-run，--yes 才真正改文件）
  cmdRun(ctx, args)
}

/** fmn config：路径 / 完整内容。 */
function cmdConfig(ctx: FmnContext, args: ParsedArgs): void {
  const show = args.positionals[0] === 'show'
  if (show) {
    printResult(ctx.opts, { ok: true, data: ctx.config }, (d) => JSON.stringify(d, null, 2))
    return
  }
  printResult(ctx.opts, { ok: true, data: { path: ctx.configPath } }, (d) => d.path)
}

/** fmn skill show / install。 */
function cmdSkill(ctx: FmnContext, args: ParsedArgs): void {
  const action = args.positionals[0]
  if (action === 'install') {
    const dest = strFlag(args, 'dest') ?? path.join(process.cwd(), '.agents', 'skills', 'fmn')
    const target = installSkill(dest)
    printResult(ctx.opts, { ok: true, data: { path: target } }, (d) => `已写入：${d.path}`)
    return
  }
  process.stdout.write(SKILL_MD + '\n')
}

/** fmn uninstall：删除配置并提示删除程序。 */
function cmdUninstall(ctx: FmnContext, args: ParsedArgs): void {
  const dryRun = boolFlag(args, 'dry-run') || !boolFlag(args, 'yes')
  const data = { configPath: ctx.configPath }
  if (dryRun) {
    printResult(ctx.opts, { ok: true, data }, (d) => `将删除：${d.configPath}\n加 --yes 确认；可执行文件 / 包请手动删除。`)
    return
  }
  try {
    if (fs.existsSync(ctx.configPath)) fs.unlinkSync(ctx.configPath)
  } catch (error) {
    fail(ctx.opts, `删除配置失败：${error instanceof Error ? error.message : String(error)}`)
  }
  printResult(ctx.opts, { ok: true, data }, (d) => `已删除配置：${d.configPath}\n如需彻底卸载，请手动删除 fmn 可执行文件 / 包，并从 PATH 中移除。`)
}

export type CommandHandler = (ctx: FmnContext, args: ParsedArgs) => void | Promise<void>

export const COMMANDS: Record<string, CommandHandler> = {
  status: cmdStatus,
  roster: cmdRoster,
  keywords: cmdKeywords,
  format: cmdFormat,
  files: cmdFiles,
  map: cmdMap,
  run: cmdRun,
  plan: cmdRun,
  e2e: cmdE2e,
  config: cmdConfig,
  skill: cmdSkill,
  uninstall: cmdUninstall,
  help: (_ctx, args) => {
    process.stdout.write(helpText(args.positionals[0]) + '\n')
  },
}

export function hasCommand(name: string): boolean {
  return name in COMMANDS || name === ''
}
