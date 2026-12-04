/**
 * 配置文件的路径解析与读写。
 *
 * 路径优先级：
 * 1. `--config <path>` 或环境变量 `FNM_CONFIG` 指定的文件；
 * 2. 用户目录下的标准位置：
 *    - Windows: %APPDATA%\fmn\fmn.config.json
 *    - macOS / Linux: $XDG_CONFIG_HOME/fmn/fmn.config.json 或 ~/.config/fmn/fmn.config.json
 *
 * 也可以用 `--config` / `FNM_CONFIG` 指向安装目录或任意固定位置，让配置跟着程序走。
 */

import fs from 'node:fs'
import os from 'node:os'
import path from 'node:path'
import { sanitizeWorkflowState } from '../../src/lib/persistence'
import { createEmptyState } from './state'
import type { FmnConfig, RunOptions } from './types'

export const FMN_CONFIG_VERSION = 1
const CONFIG_FILE = 'fmn.config.json'

export function userConfigPath(): string {
  if (process.platform === 'win32') {
    const base = process.env.APPDATA ?? path.join(os.homedir(), '.config')
    return path.join(base, 'fmn', CONFIG_FILE)
  }
  const base = process.env.XDG_CONFIG_HOME ?? path.join(os.homedir(), '.config')
  return path.join(base, 'fmn', CONFIG_FILE)
}

/** 解析本次运行要用的配置文件路径。 */
export function resolveConfigPath(opts: RunOptions): string {
  if (opts.configPath && opts.configPath.trim() !== '') return path.resolve(opts.configPath)
  const env = process.env.FNM_CONFIG
  if (env && env.trim() !== '') return path.resolve(env)
  return userConfigPath()
}

export function createEmptyConfig(): FmnConfig {
  return { version: FMN_CONFIG_VERSION, state: createEmptyState() }
}

/** 读取并净化配置；文件缺失 / 损坏时回退到空配置。 */
export function loadConfig(configPath: string): FmnConfig {
  try {
    const raw = fs.readFileSync(configPath, 'utf8')
    const parsed = JSON.parse(raw) as { version?: unknown; state?: unknown; shell?: unknown; folder?: unknown }
    const state = sanitizeWorkflowState(parsed.state) ?? createEmptyState()
    const config: FmnConfig = { version: FMN_CONFIG_VERSION, state }
    if (typeof parsed.shell === 'string') config.shell = parsed.shell as FmnConfig['shell']
    if (typeof parsed.folder === 'string') config.folder = parsed.folder
    return config
  } catch {
    return createEmptyConfig()
  }
}

/** 写回配置：先写临时文件再改名，避免中途崩溃留下半个 JSON。 */
export function saveConfig(configPath: string, config: FmnConfig): void {
  fs.mkdirSync(path.dirname(configPath), { recursive: true })
  const tmp = `${configPath}.tmp-${process.pid}`
  fs.writeFileSync(tmp, JSON.stringify(config, null, 2), 'utf8')
  fs.renameSync(tmp, configPath)
}
