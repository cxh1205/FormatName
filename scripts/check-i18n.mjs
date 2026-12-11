/**
 * 国际化一致性检查。
 *
 * 界面里出现裸码（`NO_ROSTER`）或未翻译的文案，是低级但最扎眼的错误，
 * 所以提交前必须跑这个检查：
 *
 * 1. `t('…')` 的字面量 key 必须含中文，且繁中 / 英文字典里都有；
 * 2. 界面层（src/components、src/composables、src/App.vue）里的中文
 *    必须是 `t()` / `messageOf()` 的参数，或者本身就是词典里的 key；
 * 3. 不许把「码」直接交给 `t()`（码要走 `messageOf('block', code)`）；
 * 4. 引擎层与「产出界面文案的核心文件」里的中文必须是词典里的 key，
 *    界面才翻译得动；
 * 5. `spec/messages/{zh-CN,zh-TW,en}.json` 三份键集合一致，文案不为空；
 *    `error` 段必须覆盖契约里的全部错误码。
 *
 * 用法：node scripts/check-i18n.mjs [--warn] [--json]
 */

import { join, relative } from 'node:path'
import { finish, hasFlag, readJson, readText, walkFiles } from './lib/common.mjs'

const argv = process.argv.slice(2)
const root = process.cwd()
const problems = []

const rel = (file) => relative(root, file).replace(/\\/g, '/')

/** 汉字（不含中文标点，标点不会单独成词）。 */
const HAN = /[\u3400-\u9fff]/

/** 码表的三种语言。 */
const MESSAGE_LOCALES = ['zh-CN', 'zh-TW', 'en']

/**
 * 核心里「会显示给用户」的文件。
 *
 * 其余核心文件里的中文是**数据**（列名分类用的关键词、合成表头「第 N 列」…），
 * 不是文案，不该进词典。
 */
const CORE_UI_TEXT_FILES = [
  'packages/core-ts/src/shell.ts',
  'packages/core-ts/src/types.ts',
  'packages/core-ts/src/matching.ts',
]

/* ------------------------------------------------------------------ *
 * 词典
 * ------------------------------------------------------------------ */

/** 从 TS 词典里取出所有 key（`'key': 'value'`）。 */
function dictionaryKeys(file) {
  const text = readText(file)
  if (text === null) return null
  const keys = new Set()
  const pattern = /^\s*(['"])((?:[^'"\\]|\\.)*)\1\s*:/gm
  let match
  while ((match = pattern.exec(text)) !== null) keys.add(match[2])
  return keys
}

const zhTWKeys = dictionaryKeys(join(root, 'src', 'i18n', 'zh-TW.ts'))
const enKeys = dictionaryKeys(join(root, 'src', 'i18n', 'en.ts'))
if (!zhTWKeys || !enKeys) {
  problems.push('缺少 src/i18n/zh-TW.ts 或 src/i18n/en.ts')
}

/* ------------------------------------------------------------------ *
 * 文本工具
 * ------------------------------------------------------------------ */

/** 去掉 JS 注释与 HTML 注释，只留下真正会显示的文案。 */
function stripComments(text, isVue) {
  let out = text.replace(/\/\*[\s\S]*?\*\//g, ' ')
  out = out.replace(/(^|[^:])\/\/.*$/gm, '$1')
  if (isVue) out = out.replace(/<!--[\s\S]*?-->/g, ' ')
  return out
}

/** 去掉 `t('…')` / `messageOf('…')` / `console.*(…)` 这些「已被翻译机制接管」的片段。 */
function stripTranslatable(text) {
  let out = text.replace(/\b(?:t|messageOf|messageOfCode)\(\s*(['"])((?:[^'"\\]|\\.)*)\1/g, ' ')
  out = out.replace(/\bconsole\.(?:log|info|warn|error|debug)\s*\([^)]*\)/g, ' ')
  return out
}

/** 取出文本里所有字符串字面量（含模板字符串）。 */
function stringLiterals(text) {
  const out = []
  const pattern = /(['"`])((?:[^\\]|\\.)*?)\1/g
  let match
  while ((match = pattern.exec(text)) !== null) {
    out.push({ value: match[2], quote: match[1], index: match.index })
  }
  return out
}

/* ------------------------------------------------------------------ *
 * 1 + 3：t() 的 key 与「码不能交给 t()」
 * ------------------------------------------------------------------ */

function checkTranslateCalls(file) {
  const text = readText(file)
  if (text === null) return
  const code = stripComments(text, file.endsWith('.vue'))

  // 1) t('…') 的字面量 key
  const literal = /\bt\(\s*(['"])((?:[^'"\\]|\\.)*)\1/g
  let match
  while ((match = literal.exec(code)) !== null) {
    const key = match[2]
    if (!HAN.test(key)) {
      problems.push(`${rel(file)}：t('${key}') 的 key 不是中文原文（简体界面会直接显示它）`)
      continue
    }
    if (zhTWKeys && !zhTWKeys.has(key)) {
      problems.push(`${rel(file)}：t('${key}') 缺少繁体中文翻译`)
    }
    if (enKeys && !enKeys.has(key)) {
      problems.push(`${rel(file)}：t('${key}') 缺少英文翻译`)
    }
  }

  // 3) 不许把码交给 t()
  const dynamic = /\b(?:t|messageOf)\(\s*([A-Za-z_$][\w$]*)/g
  while ((match = dynamic.exec(code)) !== null) {
    const name = match[1]
    if (/(reason|Reason|code|Code)$/.test(name)) {
      problems.push(
        `${rel(file)}：t(${name}) 传的是「码」，码要走 messageOf('block', code) 之类的码表映射`,
      )
    }
  }
}

/* ------------------------------------------------------------------ *
 * 2 + 4：界面层与核心层的裸中文
 * ------------------------------------------------------------------ */

/** 界面层：中文必须走 t()，或者本身就是词典里的 key。 */
function checkUiText(file) {
  const text = readText(file)
  if (text === null) return
  const code = stripTranslatable(stripComments(text, file.endsWith('.vue')))
  for (const literal of stringLiterals(code)) {
    if (!HAN.test(literal.value)) continue
    // 核心自动生成的占位表头「第 N 列」是**数据**（列名本身），
    // 前端必须和核心生成同样的名字，预览才对得上；显示时由 headerLabel() 翻译。
    if (/^第 \$\{[^}]*\} 列$/.test(literal.value)) continue
    const known = (zhTWKeys && zhTWKeys.has(literal.value)) || (enKeys && enKeys.has(literal.value))
    if (known) continue
    problems.push(`${rel(file)}：中文「${literal.value}」没有走 t()，其它语言下不会被翻译`)
  }
}

/** 核心 / 引擎层：产出的中文必须是词典里的 key，界面才翻译得动。 */
function checkCoreText(file) {
  const text = readText(file)
  if (text === null) return
  const code = stripTranslatable(stripComments(text, file.endsWith('.vue')))
  for (const literal of stringLiterals(code)) {
    if (!HAN.test(literal.value)) continue
    // 核心自动生成的占位表头「第 N 列」是数据，不是文案。
    if (/^第 \$\{[^}]*\} 列$/.test(literal.value)) continue
    const known = (zhTWKeys && zhTWKeys.has(literal.value)) || (enKeys && enKeys.has(literal.value))
    if (known) continue
    problems.push(`${rel(file)}：核心产出的中文「${literal.value}」不在词典里，界面翻译不了`)
  }
}

/* ------------------------------------------------------------------ *
 * 5：码表三语一致
 * ------------------------------------------------------------------ */

function checkMessageTables() {
  const tables = new Map()
  for (const locale of MESSAGE_LOCALES) {
    const path = join(root, 'spec', 'messages', `${locale}.json`)
    const data = readJson(path)
    if (!data || data.__parseError) {
      problems.push(`缺少或无法解析 spec/messages/${locale}.json`)
      continue
    }
    tables.set(locale, data)
  }
  if (tables.size !== MESSAGE_LOCALES.length) return

  const [base, ...others] = MESSAGE_LOCALES
  const baseTable = tables.get(base)
  const sections = Object.keys(baseTable)
  for (const locale of others) {
    const table = tables.get(locale)
    const localeSections = Object.keys(table)
    for (const section of sections) {
      if (!localeSections.includes(section)) {
        problems.push(`spec/messages/${locale}.json 缺少 ${section} 段`)
        continue
      }
      const baseCodes = Object.keys(baseTable[section] ?? {})
      const codes = Object.keys(table[section] ?? {})
      for (const code of baseCodes) {
        if (!codes.includes(code)) {
          problems.push(`spec/messages/${locale}.json 的 ${section} 段缺少 ${code}`)
        }
      }
      for (const code of codes) {
        if (!baseCodes.includes(code)) {
          problems.push(`spec/messages/${locale}.json 的 ${section} 段多出 ${code}`)
        }
        const text = table[section]?.[code]
        if (typeof text !== 'string' || text.trim() === '') {
          problems.push(`spec/messages/${locale}.json 的 ${section}.${code} 文案为空`)
        }
      }
    }
  }
}

/* ------------------------------------------------------------------ *
 * 执行
 * ------------------------------------------------------------------ */

const srcFiles = walkFiles(join(root, 'src'), { extensions: ['.ts', '.vue'] })
const coreTsFiles = walkFiles(join(root, 'packages', 'core-ts', 'src'), { extensions: ['.ts'] })

for (const file of srcFiles) {
  const relativePath = rel(file)
  if (relativePath.startsWith('src/i18n/')) continue // 词典本身
  if (relativePath.includes('/__tests__/')) continue
  checkTranslateCalls(file)
}

for (const file of srcFiles) {
  const relativePath = rel(file)
  if (relativePath.startsWith('src/i18n/')) continue
  if (relativePath.includes('/__tests__/')) continue
  if (
    relativePath === 'src/App.vue' ||
    relativePath.startsWith('src/components/') ||
    relativePath.startsWith('src/composables/')
  ) {
    checkUiText(file)
  } else {
    checkCoreText(file)
  }
}

for (const file of coreTsFiles) {
  const relativePath = rel(file)
  if (relativePath.includes('/__tests__/')) continue
  if (CORE_UI_TEXT_FILES.includes(relativePath)) checkCoreText(file)
}

checkMessageTables()

// 码表的 error 段必须覆盖契约里的全部错误码
const contract = readText(join(root, 'src', 'engine', 'contract.ts'))
if (contract) {
  const block = /export type EngineErrorCode =([\s\S]*?)\n/.exec(contract)
  const codes = block
    ? (block[1].match(/'([A-Z_]+)'/g) ?? []).map((item) => item.replace(/'/g, ''))
    : []
  const table = readJson(join(root, 'spec', 'messages', 'zh-CN.json'))
  const errorSection = table?.error ?? {}
  for (const code of codes) {
    if (!errorSection[code]) {
      problems.push(`spec/messages/zh-CN.json 的 error 段缺少错误码 ${code}`)
    }
  }
}

finish('check-i18n', problems, { warn: hasFlag(argv, '--warn'), json: hasFlag(argv, '--json') })
