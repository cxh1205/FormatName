# spec/ — 契约与一致性夹具

本目录是 **FormatName 的唯一规则来源**。桌面端（Rust）与网页端（TypeScript）必须实现同一份规则，
因此任何规则变更都先改这里，再改两端实现，最后补两端的夹具断言。

## 目录

| 路径 | 内容 | 谁读它 |
| :--- | :--- | :--- |
| `engine-contract.md` | 前端 ↔ 领域能力的唯一契约（Engine 接口、DTO、能力位、错误码） | 前端、Rust 外壳 |
| `roster-normalization.md` | 花名册解析与单元格 → 字符串规范化 | core-ts、core |
| `keyword-policy.md` | 列统计与关键词推荐策略 | core-ts、core |
| `matching.md` | 文件名与花名册行的匹配规则 | core-ts、core |
| `naming-and-plan.md` | 命名生成与重命名计划 | core-ts、core |
| `shell-commands.md` | 五种 shell 的命令生成 | core-ts、core |
| `workflow-rules.md` | 六步状态机的推进与重置规则 | core-ts、core |
| `state-schema.md` | 状态结构、净化、迁移与指纹 | core-ts、core |
| `file-list.md` | 文件列表解析、自然排序、文件名工具 | core-ts、core |
| `plugins.md` | 插件接口（预留，不实现） | 契约评审 |
| `conformance/*.json` | 一致性夹具：同一份输入 → 同一份期望输出 | 两端测试 |
| `messages/{zh-CN,zh-TW,en}.json` | 核心码 → 文案（三份键集合必须一致） | 前端 i18n、CLI |
| `fixtures/roster/*` | 花名册二进制夹具（xlsx / xls）与期望矩阵 | 两端测试 |
| `cli-commands.json` | fmn 命令面唯一来源 | CLI、check-skill、check-docs |
| `release-assets.json` | 产物命名唯一来源 | 发布脚本、设置页下载链接 |

## 工作纪律（spec-first）

1. **先改 spec**：任何规则变更先落到 `spec/*.md` 与 `spec/conformance/*.json`。
2. **再改两端**：`packages/core-ts/`（网页端）与 `crates/core/`（桌面端 / CLI）实现同一份规则。
3. **再补断言**：两端测试读取同一份 `spec/conformance/*.json`，逐 `id` 断言，断言处标注 case id：
   - TypeScript：`// @case <id>`
   - Rust：`#[case("<id>")]` 或 `// @case <id>`
4. **最后跑一致性**：`pnpm parity` 会检查两端的 case 覆盖；任一端缺 case 即失败。

`pnpm parity` = 两端一致性测试 + `scripts/check-parity.mjs`（case 覆盖双向校验）。

## 夹具格式

```json
{
  "area": "matching",
  "cases": [
    {
      "id": "match-numeric-boundary",
      "note": "纯数字关键词要求两侧不是数字，避免 01 命中 20190101",
      "input": { "...": "..." },
      "expected": { "...": "..." }
    }
  ]
}
```

- `id` 全局唯一，跨 area 不重名。
- `input` / `expected` 必须写全字段，不写「不关心」。
- `expected` 必须是**按 spec 目标规则**的精确值；与现状实现不同的地方在 `note` 里写明「与现状不同：…」。
- 二进制夹具（xlsx / xls）成对存放：`spec/fixtures/roster/<name>.xlsx` + `<name>.expected.json`。

## 码表（messages）

- core 只返回**码**（`reasonCode` / `problem` / `failure` / `block` / `error.code`），不产出任何文案。
- 文案由外壳按 `spec/messages/<locale>.json` 映射；三个语言的键集合必须完全一致（`pnpm test:run` 有断言）。
- 占位符形如 `{count}`、`{target}`，两端替换方式一致。
