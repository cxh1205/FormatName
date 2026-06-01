# Format Name — 智能批量文件重命名工具

基于 Vue 3 + TypeScript + Vite + Tailwind CSS 4 的纯前端 SPA，通过 Hash 路由实现导航，部署于 GitHub Pages。

## 技术栈

| 类别 | 选型 |
|------|------|
| 框架 | Vue 3 (Composition API + `<script setup>`) |
| 语言 | TypeScript 6.0 |
| 构建 | Vite 8 |
| CSS | Tailwind CSS 4 (`@tailwindcss/vite`) |
| 状态 | Pinia |
| 路由 | Vue Router (Hash 模式) |
| 测试 | Vitest (91 个测试) |
| 表格 | xlsx (Excel 解析) |

## 项目结构

```
src/
├── assets/main.css          # Tailwind 导入 + CSS 自定义属性
├── types/index.ts           # 全局 TypeScript 类型
├── utils/                   # 纯函数，与框架解耦
│   ├── fileParser.ts        # 文件名解析、4 系统命令生成
│   ├── tableParser.ts       # CSV / JSON / MD / XLSX 解析
│   ├── keywordAnalyzer.ts   # 7 级优先级关键词分析
│   ├── nameBuilder.ts       # 花名册匹配 + 文件名构建
│   └── storage.ts           # localStorage 持久化
├── stores/
│   └── workflow.ts          # Pinia 状态机（指纹变更检测）
├── components/layout/
│   └── Sidebar.vue          # 树形导航（脊柱线 + 跳线）
├── views/
│   ├── Step1View.vue        # 获取文件名
│   ├── Step2View.vue        # 导入花名册
│   ├── Step3View.vue        # 选取关键词
│   ├── Step4View.vue        # 构建命名规则
│   └── Step5View.vue        # 完成重命名
├── router/index.ts          # Hash 路由
└── __tests__/               # 6 个测试文件
```

## 工作流

```
  ① 获取文件名 ───────────────── ⑤ 完成重命名
      │                            ↑
      └── ② 导入花名册 ── ③ 选取关键词 ── ④ 构建规则
```

- **双路汇聚**：步骤 ① 可直达 ⑤（原名），也可经由 ②→③→④→⑤（花名册辅助）
- **步骤 ⑤ 解锁条件**：步骤 ① 完成 且 步骤 ②③④ 全部完成
- **指纹变更检测**：每步数据有 JSON 指纹，仅数据实际变更时触发后续失效
- **旧 OSType 迁移**：`'windows'` → `'windows-ps'`

## 关键词分析（7 级优先级）

```
P1 首选：无重复 + 文字 + 字数≥2  → 姓名
P2 首选：无重复 + 纯数字 + 字数≥2 → 学号
P3 可用：无重复 + 文字 + 字数<2
P4 可用：无重复 + 纯数字 + 字数<2
P5 备选：有重复 + 文字           → 班级
P6 备选：有重复 + 数字           → 年级
P7 不建议：空值率高 / 极短
```

匹配时按优先级依次尝试，文件名包含关键词值即视为命中，每行只匹配一次。

## 文件-花名册匹配

`nameBuilder.matchFilesToRows()` 将每个文件与花名册行进行匹配：按关键词优先级遍历，文件名包含关键词值即分配该行，已分配行不再复用。未匹配文件标记 `manual` 状态，由用户在步骤 ⑤ 中选择未使用行名或自定义。

## 系统命令

| 系统 | 列表命令 | 重命名命令 |
|------|---------|-----------|
| Windows PowerShell | `Get-ChildItem -File \| Select-Object -ExpandProperty Name` | `Rename-Item` |
| Windows CMD | `dir /b` | `ren` |
| macOS | `ls -1` | `mv` |
| Linux | `ls -1` | `mv` |

步骤 ① 和步骤 ⑤ 均有独立系统选择器，图标为 Win11 / Apple / Tux SVG。

## 状态持久化

单键 `formatname_state`，防抖 300ms 写入，`beforeunload` 同步写入，版本号校验。

## 开发命令

```bash
npm run dev          # 开发服务器
npm run build        # 类型检查 + 构建
npm run type-check   # TypeScript 类型检查
npm run test:unit    # Vitest 测试 (91 个)
```

## 主题

- 主色 `#602f88` · 企业级 SaaS 风格 · 克制、精致、信息层级清晰
