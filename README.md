<p align="center">
  <img src="https://img.shields.io/badge/Vue-3.5-4FC08D?logo=vuedotjs" alt="Vue 3">
  <img src="https://img.shields.io/badge/TypeScript-6.0-3178C6?logo=typescript" alt="TypeScript">
  <img src="https://img.shields.io/badge/Vite-8.0-646CFF?logo=vite" alt="Vite">
  <img src="https://img.shields.io/badge/Tailwind-4.3-06B6D4?logo=tailwindcss" alt="Tailwind CSS">
  <img src="https://img.shields.io/badge/License-MIT-green" alt="License">
  <img src="https://img.shields.io/badge/Tests-91%20passed-brightgreen" alt="Tests">
</p>

<h1 align="center">Format Name</h1>

<p align="center"><strong>智能批量文件重命名工具</strong></p>

<p align="center">通过花名册智能匹配，将杂乱的文件名批量重命名为规范格式。<br>纯前端运行，数据仅保存在您的浏览器中。</p>

---

## 使用场景

你是否遇到过这样的场景：收集了一大堆以学号、姓名命名的作业文件，但命名格式各不相同？

```
收集到的文件：                      期望的输出：
├── 张伟2023010101.pdf             ├── 2023010101_张伟_高三(1)班.pdf
├── 2023010102-李娜.docx           ├── 2023010102_李娜_高三(1)班.docx
├── temp_王强_v1.xlsx              ├── 2023010103_王强_高三(2)班.xlsx
├── 刘洋_2023010104_final.pptx     ├── 2023010104_刘洋_高三(2)班.pptx
├── 2023010105_backup_陈静.txt     ├── 2023010105_陈静_高三(3)班.txt
└── 新建文本文件.txt                └── ⚠ 需手动处理
```

**Format Name** 只需三步：粘贴文件名 → 导入花名册 → 自动匹配并生成重命名脚本。

## 核心功能

- **双路工作流**：直接重命名或通过花名册智能匹配
- **智能关键词匹配**：7 级优先级体系，姓名 > 学号 > 班级
- **可视化命名编排**：拖拽字段 + 连接符，所见即所得
- **多系统脚本生成**：Windows PowerShell / CMD / macOS / Linux
- **冲突检测与手动处理**：未匹配文件可选择候选名或自定义命名
- **纯前端隐私安全**：所有数据仅存储在浏览器 localStorage，不上传服务器

## 快速开始

```bash
# 安装依赖
npm install

# 启动开发服务器
npm run dev

# 运行测试
npm run test:unit

# 构建生产版本
npm run build
```

部署到 GitHub Pages 只需将 `dist/` 目录推送至 `gh-pages` 分支。

## 工作流

```
  ① 获取文件名
      │
      ├── ② 导入花名册 ── ③ 选取关键词 ── ④ 构建命名规则
      │                                        │
      └──────────────────────────────────────── ⑤ 完成重命名
```

两条路径在步骤 ⑤ 汇聚。步骤 ① 完成后可选择直接重命名或导入花名册辅助。

## 关键词匹配

格式名通过 **7 级优先级** 自动匹配文件所属行：

| 优先级 | 条件 | 示例 |
|--------|------|------|
| P1 首选 | 无重复、文字、字数 ≥ 2 | 姓名 |
| P2 首选 | 无重复、纯数字、字数 ≥ 2 | 学号 |
| P3 可用 | 无重复、文字、字数 < 2 | 缩写 |
| P4 可用 | 无重复、纯数字、字数 < 2 | 序号 |
| P5 备选 | 有重复、文字 | 班级 |
| P6 备选 | 有重复、数字 | 年级 |
| P7 不建议 | 空值率高、极短 | — |

匹配时按优先级从高到低依次尝试：优先用姓名匹配，未命中则用学号，以此类推。

## 测试数据

### 花名册

| 序号 | 姓名 | 学号 | 性别 | 班级 |
|------|------|------|------|------|
| 1 | 张伟 | 2023010101 | 男 | 高三(1)班 |
| 2 | 李娜 | 2023010102 | 女 | 高三(1)班 |
| 3 | 王强 | 2023010103 | 男 | 高三(2)班 |
| 4 | 刘洋 | 2023010104 | 女 | 高三(2)班 |
| 5 | 陈静 | 2023010105 | 女 | 高三(3)班 |
| 6 | 杨帆 | 2023010106 | 男 | 高三(3)班 |
| 7 | 赵敏 | 2023010107 | 女 | 高三(4)班 |
| 8 | 黄磊 | 2023010108 | 男 | 高三(4)班 |
| 9 | 周杰 | 2023010109 | 男 | 高三(5)班 |
| 10 | 吴婷 | 2023010110 | 女 | 高三(5)班 |

### 生成测试文件

在目标文件夹中打开 PowerShell，执行以下脚本生成随机命名的测试文件：

```powershell
$names = @("张伟","李娜","王强","刘洋","陈静","杨帆","赵敏","黄磊","周杰","吴婷")
$ids  = @("2023010101","2023010102","2023010103","2023010104","2023010105","2023010106","2023010107","2023010108","2023010109","2023010110")
$exts = @(".txt",".pdf",".docx",".xlsx",".pptx",".jpg",".png",".mp4",".zip",".csv")
$pfx  = @("temp_","backup_","old_","new_","final_","copy_","draft_","scan_","img_","data_")
$sfx  = @("_v1","_2026","_final","_backup","_draft","_edited","_scan","_copy","_1","_2")

for ($i = 0; $i -lt 8; $i++) {
    $mode = Get-Random -Minimum 1 -Maximum 6
    switch ($mode) {
        1 { $fn = "$($names[$i])$($ids[$i])$($exts[$i])" }
        2 { $fn = "$($ids[$i])-$($names[$i])$($exts[$i])" }
        3 { $fn = "$($pfx[$i])$($names[$i])$($sfx[$i])$($exts[$i])" }
        4 { $fn = "$($names[$i])_$($ids[$i])$($sfx[$i])$($exts[$i])" }
        5 { $fn = "$($ids[$i])$($sfx[$i])_$($names[$i])$($exts[$i])" }
    }
    New-Item -ItemType File -Name $fn -Force | Out-Null
    Write-Host "✓ $fn"
}
New-Item -ItemType File -Name "新建文本文件.txt" -Force | Out-Null
New-Item -ItemType File -Name "2023010111.md" -Force | Out-Null
Write-Host "✓ 干扰文件已创建"
```

执行后在文件夹中运行 `Get-ChildItem -File | Select-Object -ExpandProperty Name`，粘贴到步骤 1 中即可开始测试。

## 技术架构

```
src/
├── utils/                     # 纯函数，完全可测试
│   ├── fileParser.ts          # 文件名解析、多系统命令生成
│   ├── tableParser.ts         # CSV / JSON / Markdown / XLSX 解析
│   ├── keywordAnalyzer.ts     # 7 级优先级关键词分析
│   ├── nameBuilder.ts         # 文件名构建、花名册匹配
│   └── storage.ts             # localStorage 持久化（防抖 + 版本校验）
├── stores/
│   └── workflow.ts            # Pinia 工作流状态机（指纹变更检测）
├── views/
│   ├── Step1View.vue          # 获取文件名（4 系统 Tab + 命令指引）
│   ├── Step2View.vue          # 导入表格（文件 / 粘贴 / Markdown）
│   ├── Step3View.vue          # 选取关键词（优先级排序 + 智能推荐）
│   ├── Step4View.vue          # 构建文件名（拖拽编排 + 实时预览）
│   └── Step5View.vue          # 完成重命名（匹配结果 + 多系统脚本）
└── __tests__/                 # 91 个 Vitest 测试
    ├── fileParser.spec.ts
    ├── tableParser.spec.ts
    ├── keywordAnalyzer.spec.ts
    ├── nameBuilder.spec.ts
    └── workflow.spec.ts        # 端到端工作流测试
```

## License

[MIT](LICENSE)
