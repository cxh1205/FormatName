/**
 * 命令执行上下文：一次运行载入一份配置，命令处理完后统一写回。
 */

import { loadConfig, resolveConfigPath, saveConfig } from './config'
import type { FmnConfig, RunOptions } from './types'

export interface FmnContext {
  config: FmnConfig
  configPath: string
  opts: RunOptions
}

export function loadContext(opts: RunOptions): FmnContext {
  const configPath = resolveConfigPath(opts)
  return { config: loadConfig(configPath), configPath, opts }
}

export function persistContext(ctx: FmnContext): void {
  saveConfig(ctx.configPath, ctx.config)
}
