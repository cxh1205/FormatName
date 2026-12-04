import fs from 'node:fs'
import os from 'node:os'
import path from 'node:path'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { createEmptyConfig, loadConfig, resolveConfigPath, saveConfig } from '../config'
import { createEmptyState } from '../state'

const originalFNM_CONFIG = process.env.FNM_CONFIG

function tempDir(): string {
  return fs.mkdtempSync(path.join(os.tmpdir(), 'fmn-config-'))
}

beforeEach(() => {
  delete process.env.FNM_CONFIG
})

afterEach(() => {
  if (originalFNM_CONFIG === undefined) delete process.env.FNM_CONFIG
  else process.env.FNM_CONFIG = originalFNM_CONFIG
})

describe('config', () => {
  it('显式路径与环境变量优先于用户目录', () => {
    expect(resolveConfigPath({ json: false, configPath: 'C:/a.json' })).toBe(path.resolve('C:/a.json'))
    process.env.FNM_CONFIG = 'C:/b.json'
    expect(resolveConfigPath({ json: false })).toBe(path.resolve('C:/b.json'))
  })

  it('缺失文件回退到空配置', () => {
    const dir = tempDir()
    const config = loadConfig(path.join(dir, 'missing.json'))
    expect(config.version).toBe(1)
    expect(config.state).toEqual(createEmptyState())
  })

  it('损坏 JSON 回退到空配置', () => {
    const dir = tempDir()
    const file = path.join(dir, 'fmn.config.json')
    fs.writeFileSync(file, '{broken', 'utf8')
    const config = loadConfig(file)
    expect(config.state.step).toBe(1)
  })

  it('保存后可以读回完整状态', () => {
    const dir = tempDir()
    const file = path.join(dir, 'fmn.config.json')
    const config = createEmptyConfig()
    config.state = { ...createEmptyState(), step: 3, selectedKeywords: ['姓名'] }
    saveConfig(file, config)
    const loaded = loadConfig(file)
    expect(loaded.state.step).toBe(3)
    expect(loaded.state.selectedKeywords).toEqual(['姓名'])
  })
})
