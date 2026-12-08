import { describe, expect, it } from 'vitest'
import { utils, write } from 'xlsx'
import {
  dedupeHeaders,
  detectDelimiter,
  normalizeTable,
  parseDelimitedText,
  rosterFileKind,
  rosterSourceOf,
  rosterToTable,
  splitNonEmptyLines,
  tableToRoster,
} from '@formatname/core-ts/roster'
import { parseHtmlTable } from '../htmlTable'
import { parseXlsxArrayBuffer } from '@formatname/core-ts/xlsx'

describe('splitNonEmptyLines', () => {
  it('按行拆分并去掉空行与首尾空白', () => {
    expect(splitNonEmptyLines(' 张三.docx \r\n\r\n李四.docx\n  \n王五.docx')).toEqual([
      '张三.docx',
      '李四.docx',
      '王五.docx',
    ])
  })
})

describe('detectDelimiter', () => {
  it('优先识别制表符与逗号', () => {
    expect(detectDelimiter('姓名\t学号\n张三\t01')).toBe('\t')
    expect(detectDelimiter('姓名,学号\n张三,01')).toBe(',')
    expect(detectDelimiter('姓名;学号\n张三;01')).toBe(';')
  })
})

describe('parseDelimitedText', () => {
  it('解析带引号与字段内换行的 CSV', () => {
    const csv = '姓名,备注\n"张三","第一行\n第二行"\n李四,'
    const table = parseDelimitedText(csv)
    expect(table).toEqual([
      ['姓名', '备注'],
      ['张三', '第一行\n第二行'],
      ['李四', ''],
    ])
  })
})

describe('parseHtmlTable', () => {
  it('还原 Excel 复制出的表格并按行列展开', () => {
    const html = `
      <table>
        <tr><th>姓名</th><th>学号</th><th>班级</th></tr>
        <tr><td>张三</td><td>01</td><td rowspan="2">三班</td></tr>
        <tr><td>李四</td><td>02</td></tr>
      </table>`
    expect(parseHtmlTable(html)).toEqual([
      ['姓名', '学号', '班级'],
      ['张三', '01', '三班'],
      ['李四', '02', '三班'],
    ])
  })

  it('没有表格时返回空数组', () => {
    expect(parseHtmlTable('<p>没有表格</p>')).toEqual([])
  })
})

describe('normalizeTable', () => {
  it('补齐行宽并去掉全空行', () => {
    const table = normalizeTable([
      ['姓名', '学号', ''],
      ['张三'],
      ['', '', ''],
      ['李四', '02', '多余'],
    ])
    expect(table).toEqual([
      ['姓名', '学号', ''],
      ['张三', '', ''],
      ['李四', '02', '多余'],
    ])
  })

  it('去掉整列为空的尾部列', () => {
    expect(
      normalizeTable([
        ['姓名', '学号', ''],
        ['张三', '01', ''],
      ]),
    ).toEqual([
      ['姓名', '学号'],
      ['张三', '01'],
    ])
  })
})

describe('dedupeHeaders', () => {
  it('空表头生成列名，重名追加序号', () => {
    expect(dedupeHeaders(['姓名', '', '姓名', '姓名'])).toEqual([
      '姓名',
      '第 2 列',
      '姓名 (2)',
      '姓名 (3)',
    ])
  })
})

describe('tableToRoster', () => {
  it('有表头时首行作为表头', () => {
    const roster = tableToRoster(
      [
        ['姓名', '学号'],
        ['张三', '01'],
      ],
      true,
      'csv',
    )
    expect(roster).toEqual({
      headers: ['姓名', '学号'],
      rows: [['张三', '01']],
      source: 'csv',
    })
  })

  it('无表头时自动生成列名，首行计入数据', () => {
    const roster = tableToRoster([['张三', '01']], false, 'clipboard-html')
    expect(roster?.headers).toEqual(['第 1 列', '第 2 列'])
    expect(roster?.rows).toEqual([['张三', '01']])
  })

  it('只有表头没有数据时返回 null', () => {
    expect(tableToRoster([['姓名', '学号']], true, 'xlsx')).toBeNull()
    expect(tableToRoster([], true, 'xlsx')).toBeNull()
  })
})

describe('rosterFileKind', () => {
  it('按扩展名分派到 xlsx / text', () => {
    expect(rosterFileKind('花名册.xlsx')).toBe('xlsx')
    expect(rosterFileKind('花名册.XLS')).toBe('xlsx')
    expect(rosterFileKind('花名册.csv')).toBe('text')
    expect(rosterFileKind('花名册.tsv')).toBe('text')
  })

  it('拒绝 .txt：花名册必须是表格', () => {
    expect(rosterFileKind('花名册.txt')).toBeNull()
    expect(rosterFileKind('花名册', 'text/plain')).toBeNull()
  })

  it('扩展名不认识时用 MIME 兜底', () => {
    expect(rosterFileKind('花名册', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')).toBe('xlsx')
    expect(rosterFileKind('花名册', 'text/csv')).toBe('text')
    expect(rosterFileKind('花名册.pdf', 'application/pdf')).toBeNull()
  })

  it('csv 记为 csv 来源，其余文本按纯文本处理', () => {
    expect(rosterSourceOf('a.csv')).toBe('csv')
    expect(rosterSourceOf('a.txt')).toBe('clipboard-text')
  })
})

describe('rosterToTable', () => {
  it('把表头与数据行拼回二维表', () => {
    expect(
      rosterToTable({
        headers: ['姓名', '学号'],
        rows: [['张三', '01']],
        source: 'csv',
      }),
    ).toEqual([
      ['姓名', '学号'],
      ['张三', '01'],
    ])
  })
})

describe('parseXlsxArrayBuffer', () => {
  it('读取工作簿首表', async () => {
    const sheet = utils.aoa_to_sheet([
      ['姓名', '学号'],
      ['张三', '01'],
    ])
    const workbook = utils.book_new()
    utils.book_append_sheet(workbook, sheet, '花名册')
    const buffer = write(workbook, { bookType: 'xlsx', type: 'array' }) as ArrayBuffer

    await expect(parseXlsxArrayBuffer(buffer)).resolves.toEqual([
      ['姓名', '学号'],
      ['张三', '01'],
    ])
  })
})
