import { beforeEach, describe, expect, it, vi } from 'vitest'
import { useFileSource } from '../useFileSource'
import { resetWorkflow } from '../useWorkflow'
import { EngineError } from '../../engine/contract'

// 网页端引擎不支持列目录；这里用一个 fake engine 覆盖「桌面端读目录」这条路径。
const listFolder = vi.fn()

vi.mock('../../engine', async (importOriginal) => {
  const actual = await importOriginal<typeof import('../../engine')>()
  const base = actual.createWebEngine()
  const fake = new Proxy(base, {
    get(target, property) {
      if (property === 'capabilities') {
        return { ...target.capabilities, listFolder: true }
      }
      if (property === 'listFolder') return listFolder
      const value = Reflect.get(target, property)
      return typeof value === 'function' ? value.bind(target) : value
    },
  })
  return { ...actual, engine: fake }
})

beforeEach(async () => {
  await resetWorkflow()
  listFolder.mockReset()
})

describe('useFileSource.applyFolderPath', () => {
  it('路径有效时读取文件清单', async () => {
    listFolder.mockResolvedValue([{ name: '张三.docx', size: 12 }])
    const source = useFileSource()

    await expect(source.applyFolderPath('D:\\作业')).resolves.toBe(true)
    expect(source.entries.value).toEqual(['张三.docx'])
    expect(source.error.value).toBeNull()
    expect(listFolder).toHaveBeenCalledWith('D:\\作业')
  })

  it('路径不存在或不是文件夹时报错并保留提示', async () => {
    // 引擎只给码，文案由码表映射（不把裸码或原始错误甩给用户）。
    listFolder.mockRejectedValue(new EngineError('NOT_FOUND'))
    const source = useFileSource()

    await expect(source.applyFolderPath('D:\\不存在')).resolves.toBe(false)
    expect(source.error.value).toContain('无法使用该文件夹')
    expect(source.error.value).toContain('找不到目标')
    expect(source.error.value).not.toContain('NOT_FOUND')
    expect(source.entries.value).toEqual([])
  })

  it('空路径直接提示', async () => {
    const source = useFileSource()
    await expect(source.applyFolderPath('   ')).resolves.toBe(false)
    expect(source.error.value).toBe('请输入文件夹路径')
    expect(listFolder).not.toHaveBeenCalled()
  })
})
