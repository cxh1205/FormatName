/**
 * 表格解析工具测试
 */
import { describe, it, expect } from 'vitest'
import { parseCSV, parseJSON, parseMarkdownTable, arrayToTableData, parsePastedText } from '@/utils/tableParser'

describe('parseCSV', () => {
  it('解析基本CSV', () => {
    const result = parseCSV('姓名,部门,工号\n张三,技术部,001')
    expect(result).toHaveLength(2)
    expect(result[0]).toEqual(['姓名', '部门', '工号'])
    expect(result[1]).toEqual(['张三', '技术部', '001'])
  })

  it('处理带引号的单元格', () => {
    const result = parseCSV('"姓名","部门"\n"张三,李四","技术部"')
    expect(result[1]![0]).toBe('张三,李四')
  })

  it('处理转义的引号', () => {
    const result = parseCSV('"他说""你好"""')
    expect(result[0]![0]).toBe('他说"你好"')
  })

  it('处理空文件', () => {
    const result = parseCSV('')
    expect(result).toEqual([])
  })
})

describe('parseJSON', () => {
  it('解析对象数组格式', () => {
    const json = '[{"name":"张三","dept":"技术部"},{"name":"李四","dept":"产品部"}]'
    const result = parseJSON(json)
    expect(result).toHaveLength(3) // 表头 + 2行
    expect(result[0]).toEqual(['name', 'dept'])
    expect(result[1]).toEqual(['张三', '技术部'])
  })

  it('解析二维数组格式', () => {
    const json = '[["姓名","部门"],["张三","技术部"]]'
    const result = parseJSON(json)
    expect(result).toHaveLength(2)
    expect(result[0]).toEqual(['姓名', '部门'])
  })

  it('空数组返回空', () => {
    expect(parseJSON('[]')).toEqual([])
  })
})

describe('parseMarkdownTable', () => {
  it('解析标准 MD 表格', () => {
    const md = '| 姓名 | 部门 |\n| --- | --- |\n| 张三 | 技术部 |'
    const result = parseMarkdownTable(md)
    expect(result.columns).toHaveLength(2)
    expect(result.columns[0]!.name).toBe('姓名')
    expect(result.rows[0]![0]).toBe('张三')
  })

  it('没有分隔行时抛出错误', () => {
    expect(() => parseMarkdownTable('| 姓名 | 部门 |\n| 张三 | 技术部 |')).toThrow()
  })
})

describe('arrayToTableData', () => {
  it('将二维数组转换为 TableData', () => {
    const data = [['姓名', '部门'], ['张三', '技术部']]
    const result = arrayToTableData(data)
    expect(result.columns).toHaveLength(2)
    expect(result.rowCount).toBe(1)
    expect(result.columns[0]!.name).toBe('姓名')
    expect(result.columns[0]!.values).toEqual(['张三'])
  })

  it('处理空数组', () => {
    const result = arrayToTableData([])
    expect(result.columns).toHaveLength(0)
    expect(result.rowCount).toBe(0)
  })

  it('补齐列数不一致的行', () => {
    const data = [['A', 'B'], ['1']]
    const result = arrayToTableData(data)
    expect(result.columns).toHaveLength(2)
    expect(result.rows[0]![1]).toBe('')
  })
})

describe('parsePastedText', () => {
  it('自动检测 JSON 对象数组', () => {
    const text = '[{"a":"1"},{"a":"2"}]'
    const result = parsePastedText(text)
    expect(result[0]).toEqual(['a'])
  })

  it('自动检测 Markdown 表格', () => {
    const text = '| A | B |\n| --- | --- |\n| 1 | 2 |'
    const result = parsePastedText(text)
    expect(result[0]).toContain('A')
  })

  it('自动检测 CSV', () => {
    const text = 'A,B\n1,2'
    const result = parsePastedText(text)
    expect(result[0]).toEqual(['A', 'B'])
  })
})
