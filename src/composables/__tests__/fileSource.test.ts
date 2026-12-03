import { beforeEach, describe, expect, it, vi } from 'vitest'
import { listFiles } from '../../lib/backend'
import { useFileSource } from '../useFileSource'
import { resetWorkflow } from '../useWorkflow'

vi.mock('../../lib/backend', async (importOriginal) => {
  const actual = await importOriginal<typeof import('../../lib/backend')>()
  return { ...actual, listFiles: vi.fn() }
})

const mockedListFiles = vi.mocked(listFiles)

beforeEach(async () => {
  await resetWorkflow()
  mockedListFiles.mockReset()
})

describe('useFileSource.applyFolderPath', () => {
  it('路径有效时读取文件清单', async () => {
    mockedListFiles.mockResolvedValue([{ name: '张三.docx', size: 12 }])
    const source = useFileSource()

    await expect(source.applyFolderPath('D:\\作业')).resolves.toBe(true)
    expect(source.entries.value).toEqual(['张三.docx'])
    expect(source.error.value).toBeNull()
  })

  it('路径不存在或不是文件夹时报错并保留提示', async () => {
    mockedListFiles.mockRejectedValue(new Error('目录不存在或不可读：D:\\不存在'))
    const source = useFileSource()

    await expect(source.applyFolderPath('D:\\不存在')).resolves.toBe(false)
    expect(source.error.value).toContain('无法使用该文件夹')
    expect(source.error.value).toContain('目录不存在')
    expect(source.entries.value).toEqual([])
  })

  it('空路径直接提示', async () => {
    const source = useFileSource()
    await expect(source.applyFolderPath('   ')).resolves.toBe(false)
    expect(source.error.value).toBe('请输入文件夹路径')
    expect(mockedListFiles).not.toHaveBeenCalled()
  })
})
