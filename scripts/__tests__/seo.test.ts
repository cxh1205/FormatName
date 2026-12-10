import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { describe, expect, it } from 'vitest'
import { repoRoot } from '../release-assets.mjs'

const root = repoRoot()

function read(...parts: string[]): string {
  return readFileSync(join(root, ...parts), 'utf8')
}

const SITE = 'https://cxh1205.github.io/FormatName/'

describe('网页版 SEO 元信息', () => {
  const html = read('index.html')

  it('有描述、关键词、规范地址与收录指令', () => {
    expect(html).toMatch(/<meta\s+name="description"\s+content="[^"]{40,}"/)
    expect(html).toMatch(/<meta\s+name="keywords"\s+content="[^"]{40,}"/)
    expect(html).toContain(`<link rel="canonical" href="${SITE}" />`)
    expect(html).toMatch(/<meta\s+name="robots"\s+content="index, follow/)
  })

  it('关键词覆盖中英两侧的用户说法', () => {
    const keywords = /<meta\s+name="keywords"\s+content="([^"]+)"/.exec(html)?.[1] ?? ''
    for (const word of [
      '批量重命名',
      '一键重命名',
      '快速重命名',
      '自动重命名',
      '作业重命名',
      '花名册重命名',
      '未交名单',
      '辅导员工具',
      'bulk rename',
      'batch rename',
      'one click rename',
      'rename homework',
    ]) {
      expect(keywords).toContain(word)
    }
  })

  it('标题带关键词，不是光秃秃的品牌名', () => {
    const title = /<title>([^<]+)<\/title>/.exec(html)?.[1] ?? ''
    expect(title).toContain('FormatName')
    expect(title).toContain('批量重命名')
  })

  it('有 Open Graph、Twitter Card 与结构化数据', () => {
    expect(html).toContain('property="og:title"')
    expect(html).toContain('property="og:url"')
    expect(html).toContain('property="og:image"')
    expect(html).toContain('name="twitter:card"')
    expect(html).toContain('"@type": "SoftwareApplication"')
  })

  it('版本号走占位符，不在 HTML 里硬编码', () => {
    expect(html).toContain('%APP_VERSION%')
    expect(html).not.toMatch(/\d+\.\d+\.\d+/)
  })
})

describe('搜索引擎爬取入口', () => {
  it('robots.txt 放行收录并指向 sitemap', () => {
    const robots = read('public', 'robots.txt')
    expect(robots).toMatch(/User-agent:\s*\*/)
    expect(robots).toMatch(/Allow:\s*\//)
    expect(robots).toContain(`Sitemap: ${SITE}sitemap.xml`)
  })

  it('sitemap.xml 列出站点首页', () => {
    const sitemap = read('public', 'sitemap.xml')
    expect(sitemap).toContain('<loc>' + SITE + '</loc>')
  })
})
