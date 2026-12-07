/**
 * 插件宿主骨架。
 *
 * FormatName 的插件是「可独立分发的外部二进制 + 一份 manifest」，不是 Tauri 的
 * Rust 插件（那是编译期依赖，无法运行时安装）。3.0 只把生命周期接口定下来：
 * registerManifest / install / uninstall / run / getInstances。
 *
 * 硬边界：**3.0 中 useAnalysis.ts 不调用 run()**，第 5 步的映射完全基于文件名。
 */

import { reactive } from 'vue'
import type { ExtractResult, PluginInstance, PluginManifest, PluginRunOptions } from './types'
import { isTauri } from './backend'

/** 已注册的 manifest。 */
const manifests = new Map<string, PluginManifest>()

/** 运行时实例。用 reactive Map，界面可直接订阅状态变化。 */
const instances = reactive(new Map<string, PluginInstance>())

/** 内置的插件清单。3.0 里只有纯文本插件是「可用」的，其余标记为即将推出。 */
export const BUILTIN_MANIFESTS: readonly PluginManifest[] = [
  {
    id: 'text-plain',
    name: '纯文本提取',
    version: '0.1.0',
    description: '占位实现，用于验证插件调用链：读取 .txt / .md 的原始文本。',
    supportedExtensions: ['.txt', '.md'],
    runtimeDependency: 'none',
    installSource: { github: 'https://github.com/formatname/plugin-text' },
    capabilities: ['extract-text'],
    requiresProgress: false,
    requiresCancel: false,
    status: 'available',
  },
  {
    id: 'office-docx',
    name: 'Office 文档',
    version: '0.1.0',
    description: '从 .docx / .doc / .pptx 中提取正文，依赖 pandoc。',
    supportedExtensions: ['.docx', '.doc', '.pptx'],
    runtimeDependency: 'pandoc',
    installSource: { github: 'https://github.com/formatname/plugin-office' },
    capabilities: ['extract-text'],
    requiresProgress: true,
    requiresCancel: true,
    status: 'planned',
  },
  {
    id: 'pdf-text',
    name: 'PDF 文本',
    version: '0.1.0',
    description: '提取 PDF 的文本层，扫描版 PDF 需要 OCR 插件。',
    supportedExtensions: ['.pdf'],
    runtimeDependency: 'none',
    installSource: { github: 'https://github.com/formatname/plugin-pdf' },
    capabilities: ['extract-text'],
    requiresProgress: true,
    requiresCancel: true,
    status: 'planned',
  },
  {
    id: 'ocr-image',
    name: '图片 OCR',
    version: '0.1.0',
    description: '识别作业照片里的姓名，支持 .png / .jpg / .webp。',
    supportedExtensions: ['.png', '.jpg', '.jpeg', '.webp'],
    runtimeDependency: 'none',
    installSource: { gitcode: 'https://gitcode.com/formatname/plugin-ocr' },
    capabilities: ['ocr'],
    requiresProgress: true,
    requiresCancel: true,
    status: 'planned',
  },
  {
    id: 'media-semantic',
    name: '音视频语义',
    version: '0.1.0',
    description: '从录音、视频里提取学生信息，后续版本提供。',
    supportedExtensions: ['.mp3', '.wav', '.mp4', '.mov'],
    runtimeDependency: 'none',
    installSource: { github: 'https://github.com/formatname/plugin-media' },
    capabilities: ['extract-semantic'],
    requiresProgress: true,
    requiresCancel: true,
    status: 'planned',
  },
]

/** 注册一份 manifest。重复注册会覆盖描述但保留安装状态。 */
export function registerManifest(manifest: PluginManifest): PluginInstance {
  if (!manifest.id || !manifest.name) {
    throw new Error('插件 manifest 缺少 id 或 name')
  }
  manifests.set(manifest.id, manifest)
  const existing = instances.get(manifest.id)
  if (existing) {
    existing.manifest = manifest
    return existing
  }
  const instance: PluginInstance = { manifest, status: 'not-installed' }
  instances.set(manifest.id, instance)
  return instance
}

/** 注册全部内置清单。幂等，界面挂载时调用即可。 */
export function registerBuiltins(): void {
  for (const manifest of BUILTIN_MANIFESTS) {
    if (!instances.has(manifest.id)) registerManifest(manifest)
  }
}

/** 当前全部插件实例，可用的排在前面。 */
export function getInstances(): PluginInstance[] {
  return [...instances.values()].sort((a, b) => {
    if (a.manifest.status !== b.manifest.status) {
      return a.manifest.status === 'available' ? -1 : 1
    }
    return a.manifest.name.localeCompare(b.manifest.name, 'zh-CN')
  })
}

export function getInstance(pluginId: string): PluginInstance | undefined {
  return instances.get(pluginId)
}

/** 该插件在 3.0 中是否允许安装。 */
export function canInstall(manifest: PluginManifest): boolean {
  return manifest.status === 'available'
}

/**
 * 安装插件。
 * 3.0 不实现真实下载：status 为 available 的插件直接标记为已安装，
 * 用于验证「注册 → 安装 → 调用」的链路；false 的插件直接拒绝。
 */
export async function install(pluginId: string): Promise<PluginInstance> {
  const instance = instances.get(pluginId)
  if (!instance) throw new Error(`插件未注册：${pluginId}`)
  if (instance.manifest.status !== 'available') {
    throw new Error('内容识别将在后续版本提供，3.0 仅基于文件名匹配。')
  }
  if (instance.status === 'installed') return instance

  instance.status = 'installing'
  try {
    // 3.0 没有真实下载；这里保留异步边界，3.1 接入下载时不需要改调用方。
    await Promise.resolve()
    instance.status = 'installed'
    return instance
  } catch (error) {
    instance.status = 'error'
    throw error
  }
}

/** 卸载插件：回到未安装状态。 */
export function uninstall(pluginId: string): PluginInstance {
  const instance = instances.get(pluginId)
  if (!instance) throw new Error(`插件未注册：${pluginId}`)
  instance.status = 'not-installed'
  instance.binaryPath = undefined
  return instance
}

/**
 * 调用插件。
 *
 * 3.0 只定签名不落地：useAnalysis.ts 不允许调用本函数。
 * 3.1 接入时在这里换成 backend 侧的 run_plugin 调用即可，调用方无需改动。
 */
export async function run(
  pluginId: string,
  filePath: string,
  options: PluginRunOptions = {},
): Promise<ExtractResult> {
  const instance = instances.get(pluginId)
  if (!instance) throw new Error(`插件未注册：${pluginId}`)
  if (options.signal?.aborted) throw new DOMException('插件调用已取消', 'AbortError')
  if (instance.manifest.status !== 'available') {
    throw new Error('内容识别将在后续版本提供，3.0 仅基于文件名匹配。')
  }
  if (!isTauri()) throw new Error('插件调用需要桌面端环境')
  throw new Error(`3.0 未启用内容提取：${pluginId} 无法处理 ${filePath}`)
}

/** 测试用：清空注册表。 */
export function resetPluginHost(): void {
  manifests.clear()
  instances.clear()
}
